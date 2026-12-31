"""One matching rule shared by product validation and spreadsheet imports."""


def normalize_code(value):
    """Turn codes such as ' a-1 ' and 'A1' into the same matching key."""
    # Remove ASCII hyphens and all Unicode whitespace; retain other punctuation.
    return ''.join(str('' if value is None else value).upper().replace('-', '').split())
