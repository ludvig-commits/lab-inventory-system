"""mice.py - mouse inventory functions.

Works on a list of cage dictionaries (see data_access.load_mice).
This module does not import any other project module.
"""

import datetime
import re


def text_or_dash(value):
    """Text for a normal field: a dash if the value is missing."""
    if value is None:
        return "-"
    return str(value)


def count_text(count):
    """Missing number of mice is 'unknown', never 0."""
    if count is None:
        return "unknown"
    return str(count)


def find_duplicate_cages(mice):
    """Return a list of cage numbers that appear more than once."""
    seen = []
    duplicates = []
    for m in mice:
        if m["cage"] in seen and m["cage"] not in duplicates:
            duplicates.append(m["cage"])
        seen.append(m["cage"])
    return duplicates


def print_details(m, only_if_cut=False, width=None):
    """Print the full Experiment and Comment of a cage on an indented line
    (nothing if both are empty). With only_if_cut=True the line is printed
    only when the table already shows a shortened version (width = the
    number of characters the table shows for each field)."""
    parts = []
    for field, label in (("experiment", "Experiment"), ("comment", "Comment")):
        value = m[field]
        if value is None:
            continue
        if only_if_cut and len(str(value)) <= width:
            continue
        parts.append(f"{label}: {value}")
    if parts:
        print("      " + "   ".join(parts))


def show_mice(mice, all_mice=None):
    """Print cages as a table. Duplicate cage numbers get a warning.
    all_mice is the full list, used to detect duplicates when only
    search results are shown (default: the list itself)."""
    if len(mice) == 0:
        print("No mouse cages to show.")
        return
    if all_mice is None:
        all_mice = mice
    duplicates = find_duplicate_cages(all_mice)

    print(f"{'Cage':<22}{'Background':<12}{'Male':<9}{'Female':<9}"
          f"{'Birth date':<12}{'Label':<30}{'Owner':<9}")
    print("-" * 103)
    for m in mice:
        line = (f"{m['cage']:<22}"
                f"{text_or_dash(m['background']):<12}"
                f"{count_text(m['males']):<9}"
                f"{count_text(m['females']):<9}"
                f"{text_or_dash(m['birth_date']):<12}"
                f"{text_or_dash(m['label']):<30}"
                f"{text_or_dash(m['owner']):<9}")
        if m["cage"] in duplicates:
            line += "  WARNING: duplicate cage number"
        print(line)
        print_details(m)
    print(f"\n{len(mice)} cage(s).")


def short(value, width):
    """Text of a field, cut to a maximum width (for tables)."""
    text = text_or_dash(value)
    if len(text) > width:
        text = text[:width - 3] + "..."
    return text


def show_mice_choices(mice, all_mice):
    """Print cages with a number in front, so the user can choose one.
    The Excel row and more columns are shown, so that cages with the same
    cage number can be told apart."""
    duplicates = find_duplicate_cages(all_mice)
    print("No.  = selection number: type THIS number to choose a cage")
    print("Excel row = row in the worksheet (information only, do not type it)")
    print("Cage = the cage identifier (its name), not a selection number")
    print(f"{'No.':<5}{'Excel row':<10}{'Cage':<16}{'Backgr.':<9}{'M':<9}{'F':<9}"
          f"{'Birth date':<12}{'Label':<12}{'Owner':<10}{'Experiment':<14}{'Comment':<22}")
    print("-" * 128)
    for position, m in enumerate(mice, start=1):
        line = (f"{position:<5}{m['row']:<10}{short(m['cage'], 15):<16}"
                f"{short(m['background'], 8):<9}"
                f"{count_text(m['males']):<9}{count_text(m['females']):<9}"
                f"{short(m['birth_date'], 11):<12}{short(m['label'], 11):<12}"
                f"{short(m['owner'], 9):<10}{short(m['experiment'], 13):<14}"
                f"{short(m['comment'], 21):<22}")
        if m["cage"] in duplicates:
            line += " (duplicate cage no.)"
        print(line)
        print_details(m, only_if_cut=True, width=13)    # full text if the table cut it
    print(f"\n{len(mice)} cage(s).")


# Fields that can be edited: (field name, label shown to the user)
EDIT_FIELDS = [
    ("number", "Number"),
    ("cage", "Cage number"),
    ("background", "Genetic background"),
    ("males", "Males"),
    ("females", "Females"),
    ("birth_date", "Birth date (YYYY.MM.DD)"),
    ("label", "Label"),
    ("owner", "Owner"),
    ("experiment", "Experiment"),
    ("comment", "Comment"),
]


def next_number(mice):
    """The next free 'number' (one more than the highest number used)."""
    highest = 0
    for m in mice:
        if m["number"] is not None and m["number"] > highest:
            highest = m["number"]
    return highest + 1


def other_cages_with_number(mice, cage, record=None):
    """Return the records that already use this cage number
    (not counting 'record' itself)."""
    found = []
    for m in mice:
        if m is not record and m["cage"] == cage:
            found.append(m)
    return found


def parse_birth_date(text):
    """Accept YYYY.MM.DD (also with - or /) or YYYY.MM. (month only, which
    already exists in the data). Returns (text in YYYY.MM.DD form, None)
    or (None, error message)."""
    cleaned = text.strip().replace("-", ".").replace("/", ".")
    parts = cleaned.rstrip(".").split(".")
    ok = len(parts) in (2, 3) and all(p.isdecimal() for p in parts)
    if ok and len(parts[0]) == 4 and len(parts[1]) in (1, 2):
        try:
            if len(parts) == 3:
                datetime.date(int(parts[0]), int(parts[1]), int(parts[2]))
                return f"{parts[0]}.{int(parts[1]):02d}.{int(parts[2]):02d}", None
            datetime.date(int(parts[0]), int(parts[1]), 1)
            return f"{parts[0]}.{int(parts[1]):02d}.", None
        except ValueError:
            pass    # impossible date such as 2026.02.30
    return None, f"'{text.strip()}' is not a valid date. Use YYYY.MM.DD, e.g. 2026.03.11."


def validate_field(field, text):
    """Check one typed value for a mouse field.
    Returns (value, None) if valid or (None, error message) if not.
    '-' means 'no value' (the field is cleared and stays unknown/empty)."""
    text = text.strip()
    empty = (text == "" or text == "-")

    if any(ord(c) < 32 or ord(c) == 127 for c in text):
        return None, "Text cannot contain control characters (tabs, line breaks)."
    if text.startswith("="):
        return None, "Text cannot start with '=' (Excel would treat it as a formula)."
    if field == "cage":
        if empty:
            return None, "The cage number cannot be empty."
        return " ".join(text.split()), None
    if field == "number":
        if not text.isdecimal() or int(text) < 1:
            return None, "The number must be a whole number of 1 or more."
        return int(text), None
    if empty:
        return None, None
    if field in ("males", "females"):
        if text.lower() == "unknown":
            return None, None
        if not text.isdecimal():
            return None, "The number of mice must be a whole number (0, 1, 2, ...); '-' = unknown."
        return int(text), None
    if field == "birth_date":
        return parse_birth_date(text)
    return text, None       # background, label, owner, experiment, comment


# Existing cage numbers look like 112-00111-03, 112-00170-15 (51?) or 13.
# Any other non-empty text is still ACCEPTED (nothing valid is rejected), but
# the program asks the user to confirm a format that is not like the existing ones.
COMMON_CAGE_FORMAT = re.compile(r"^\d{3}-\d{5}-\d{1,3}( \(.*\))?$|^\d{1,4}$")


def cage_format_warning(cage):
    """Warning text if the cage number looks unlike the existing ones,
    else None. This is only a warning, never a rejection."""
    if COMMON_CAGE_FORMAT.match(cage):
        return None
    return (f"'{cage}' does not look like the usual cage numbers "
            f"(e.g. 112-00111-03, 112-00170-15 (51?) or 13).")


# Typing mistakes such as 40 instead of 4 are caught by asking "Is this correct?"
# for a count above this level. This is NOT a maximum: the user can confirm any
# value. The level is a proposal that still has to be agreed with the laboratory.
CONFIRM_MICE_ABOVE = 10


def large_count_warning(field, value):
    """Warning text if males/females is unusually large, else None."""
    if field in ("males", "females") and value is not None and value > CONFIRM_MICE_ABOVE:
        return f"{value} mice in one cage is unusually many (more than {CONFIRM_MICE_ABOVE})."
    return None


def known_backgrounds(mice):
    """The genetic backgrounds already used in the inventory (no repeats)."""
    found = []
    for m in mice:
        if m["background"] is not None and m["background"] not in found:
            found.append(m["background"])
    return found


def background_warning(background, mice):
    """Warning text if this genetic background has not been used before
    (it could be a typing mistake), else None. Any text is still allowed
    after confirmation; nothing is rejected. Case differences count as
    different spellings, because the file keeps the text as typed."""
    known = known_backgrounds(mice)
    if background is None or background in known or len(known) == 0:
        return None
    for k in known:
        if k.lower() == background.lower():
            return (f"'{background}' differs only in upper/lower case from the "
                    f"existing '{k}'.")
    return (f"'{background}' has not been used before. Existing backgrounds: "
            f"{', '.join(known)}.")


def search_by_cage(mice, text):
    """Return cages whose cage number contains the text."""
    text = text.strip().lower()
    results = []
    for m in mice:
        if text in m["cage"].lower():
            results.append(m)
    return results


def search_by_background(mice, text):
    """Return cages whose genetic background contains the text."""
    text = text.strip().lower()
    results = []
    for m in mice:
        if m["background"] is not None and text in m["background"].lower():
            results.append(m)
    return results


def count_known_mice(mice):
    """Return (males, females, cages_with_unknown_counts).
    Unknown counts are NOT added as zero; they are counted separately."""
    males = 0
    females = 0
    unknown_cages = 0
    for m in mice:
        if m["males"] is None and m["females"] is None:
            unknown_cages += 1
            continue
        if m["males"] is not None:
            males += m["males"]
        if m["females"] is not None:
            females += m["females"]
    return males, females, unknown_cages

