from typing import Self, final


@final
class UnsetType:
    _instance: Self | None = None

    def __new__(cls) -> Self:
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    def __repr__(self) -> str:
        return "Not Provided"

    def __bool__(self) -> bool:
        return False


UNSET = UnsetType()
