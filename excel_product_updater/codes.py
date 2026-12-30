"""One matching rule shared by product validation and spreadsheet imports."""


def normalize_code(value):
    # Remove ASCII hyphens and all Unicode whitespace; retain other punctuation.
    return ''.join(str('' if value is None else value).upper().replace('-', '').split())
