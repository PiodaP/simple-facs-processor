import re
from collections.abc import Callable
from typing import Final, Literal, NamedTuple, overload

from simple_facs_processor.utils.unset import UNSET, UnsetType


class MatchResult(NamedTuple):
    cleaned_text: str
    match: RegexMatch
    canonical: str


class RegexMatch(NamedTuple):
    full_match: str
    groups: tuple[str, ...] | None


class AnchorNameWrapper:
    def __init__(
        self,
        title: str,
        str_pattern: str | re.Pattern[str],
        description: str | None = None,
        canonical_name_builder: Callable[[RegexMatch], str] | None = None,
        canonical_name: str | None = None,
    ):
        self._title = title
        self._description = description
        self._str_pattern: Final[re.Pattern[str]] = (
            str_pattern
            if isinstance(str_pattern, re.Pattern)
            else re.compile(str_pattern)
        )
        self._str_pattern_case_insensitive: Final[re.Pattern[str]] = re.compile(
            self._str_pattern.pattern,
            re.IGNORECASE,
        )
        self._canonical_name: Final[str | None] = canonical_name
        self._canonical_name_builder: Final[Callable[[RegexMatch], str] | None] = (
            canonical_name_builder
        )
        self._expected_groups: Final[int] = self._str_pattern.groups
        if self._canonical_name is None and self._canonical_name_builder is None:
            msg = f"Pattern {self._str_pattern.pattern} doesn't have a way to create canonical value."
            raise ValueError(msg)
        if (
            self._canonical_name is not None
            and self._canonical_name_builder is not None
        ):
            msg = f"Pattern {self._str_pattern.pattern} has both static canonical name and a canonical name builder, which will result in ambiguous canonical name."
            raise ValueError(msg)
        self._cache: dict[str, MatchResult | None] = {}

    @property
    def title(self) -> str:
        return self._title

    @property
    def description(self) -> str | None:
        return self._description

    def get_canonical(self, regex_match: RegexMatch | None = None) -> str:
        if self._canonical_name is not None:
            return self._canonical_name
        if self._canonical_name_builder is not None:
            if regex_match is not None:
                return self._canonical_name_builder(regex_match)
            msg = f"{self} doesn't have a static canonical, using canonical name builder can not leave text as None."
            raise ValueError(msg)
        msg = f"{self} doesn't have a valid way to get canonical name."
        raise ValueError(msg)

    def _reprenst(self) -> str:
        return f"AnchorNameWrapper< {self._title} {self._str_pattern.pattern} >"

    def __repr__(self) -> str:
        return self._reprenst()

    def __str__(self) -> str:
        return self._reprenst()

    def __hash__(self) -> int:
        return hash(
            (
                self._str_pattern.pattern,
                self._canonical_name,
            )
        )

    def __eq__(self, other: object) -> bool:
        if not isinstance(other, AnchorNameWrapper):
            return False
        return bool(
            self._str_pattern.pattern == other._str_pattern.pattern
            and self._canonical_name == other._canonical_name
        )

    @overload
    def match_text(
        self,
        text: str,
        *,
        remove_strategy: Literal["full_match", "groups"] = "full_match",
        case_sensitive: bool = False,
    ) -> MatchResult: ...
    @overload
    def match_text(
        self,
        text: str,
        *,
        remove_strategy: Literal["full_match", "groups"] = "full_match",
        case_sensitive: bool = False,
        raise_if_not_found: bool = False,
    ) -> MatchResult | None: ...
    def match_text(
        self,
        text: str,
        *,
        remove_strategy: Literal["full_match", "groups"] = "full_match",
        case_sensitive: bool = False,
        raise_if_not_found: bool = True,
    ) -> MatchResult | None:
        if not isinstance(text, str):
            return None
        cache_key = self._build_cache_key(
            text,
            case_sensitive=case_sensitive,
        )
        cached = self._cache.get(cache_key, UNSET)
        not_found_err = f"Expect matches for pattern {self._str_pattern.pattern} but not found: {text}"
        if not isinstance(cached, UnsetType):
            if cached is None and raise_if_not_found:
                raise ValueError(not_found_err)
            return cached
        cleaned, matches = self._extract_and_remove(
            text,
            remove_strategy,
            case_sensitive=case_sensitive,
        )

        if len(matches) == 0:
            if raise_if_not_found:
                raise ValueError(not_found_err)
            self._cache[cache_key] = None
            return None
        matches = list(set(matches))

        if len(matches) > 1:
            msg = f"Found multiple matches: {matches}, it's impossible to determine the canonical cleanly."
            raise ValueError(msg)
        match_result = matches[0]

        canonical = self.get_canonical(match_result)

        result = MatchResult(
            cleaned_text=cleaned,
            match=match_result,
            canonical=canonical,
        )
        self._cache[cache_key] = result
        return result

    def _build_cache_key(
        self,
        text: str,
        *,
        case_sensitive: bool,
    ) -> str:
        return f"case_sensitive{case_sensitive}|{text}"

    def _extract_and_remove(
        self,
        text: str,
        remove_strategy: Literal["full_match", "groups"],
        *,
        case_sensitive: bool,
    ) -> tuple[str, list[RegexMatch]]:
        matches: list[RegexMatch] = []
        parts: list[str] = []
        cursor = 0
        pattern = (
            self._str_pattern if case_sensitive else self._str_pattern_case_insensitive
        )

        for match in pattern.finditer(text):
            raw_groups = match.groups()
            matches.append(
                RegexMatch(
                    full_match=match.group(0),
                    groups=raw_groups or None,
                )
            )

            if remove_strategy == "full_match" or not raw_groups:
                start, end = match.span(0)
                parts.append(text[cursor:start])
                cursor = end
            else:
                # Handle capturing groups in order (clamping cursor for nested groups)
                for i in range(1, len(raw_groups) + 1):
                    if match.group(i) is not None:
                        start, end = match.span(i)
                        if start > cursor:
                            parts.append(text[cursor:start])
                        cursor = max(cursor, end)

        parts.append(text[cursor:])
        return "".join(parts), matches
