
class GeneralSettings:

    general_file_patterns = {'date': r'(?<!\d)\d{8}(?!\d)',
                             'file_part': r'\bpart\s*\d+\b|[\W_]+part\s*\d+[\W_]+',
                             'note': r'[\W_]{1}\([^\(^\)]*\)[\W_]{1}'}





