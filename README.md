# Lab Inventory System

A terminal (menu-driven) program for managing a laboratory inventory kept in an Excel workbook: secondary antibodies (stored at -20 C) and mouse cages. It supports searching, stock tracking and editing, and automatically makes a backup of the workbook before every save.

## Features

- List and search secondary antibodies
- Register antibody use (subtract volume), restocks, and manual correction of tubes and volumes (menu 9)
- Low-stock report (5 uL or less)
- List mouse cages; search by cage number or genetic background
- Edit an existing mouse cage or add a new one (with input validation and duplicate-cage detection)
- Search the entire laboratory inventory (all worksheets) at once
- Searches accept partial terms (e.g. `Alexa`, `00149`), ignore upper/lower case, and explain how to refine an empty result (partial names, catalogue numbers and cage numbers are accepted)
- Mouse cage lists show Experiment and Comment
- Automatic timestamped backup in `backups/` before any change is saved

## Menu

The menu is grouped; option numbers are unchanged:

- **Antibodies:** 1 show all, 2 search, 7 register use, 8 register restock, 9 correct tubes / volumes manually, 10 low-stock list
- **Mouse cages:** 3 show all, 4 search by cage number, 5 search by genetic background, 11 edit, 12 add
- **Whole laboratory:** 6 search entire laboratory inventory (all worksheets)
- 0 quit

When choosing a cage or antibody from a list, type the **selection number** in the `No.` column. This is not the Excel row (shown for information) and not the cage identifier.

## Unknown values and safeguards

- Unknown quantities are kept distinct from zero. For mouse counts, Enter / `-` / `unknown` = unknown; type `0` only if there really are none. An unknown antibody volume stays unknown until entered; an empty tube count in Excel is read as 0 tubes.
- Option 9 **replaces** the number of tubes and/or the initial/remaining volumes (Enter keeps a value). Restocking (option 8) still **adds** to them; its calculation is unchanged pending confirmation with the laboratory.
- There is no maximum on quantities. Unusually large entries only trigger an "Is this correct?" question, so typing errors (e.g. 9999 µL) are caught. The warning levels are proposals, defined as constants and still to be agreed with the laboratory: `CONFIRM_TUBES_ABOVE = 20`, `CONFIRM_VOLUME_ABOVE = 1000` (µL) in `antibodies.py` and `CONFIRM_MICE_ABOVE = 10` (per sex per cage) in `mice.py`.
- Genetic background: any text is accepted (nothing existing is rejected). A background not used before (e.g. a typo, or `icr` instead of `ICR`) shows the existing values and asks for confirmation.
- Cage numbers: every existing format (`112-00111-03`, `112-00170-15 (51?)`, `13`) is accepted. Empty values, control characters and text starting with `=` are rejected; other unusual formats ask for confirmation. Duplicate cage numbers still ask for confirmation.

## Modules

| File | Purpose |
|------|---------|
| `main.py` | Terminal menu and user interaction; program entry point |
| `data_access.py` | Reading and writing the Excel workbook, cleaning values, creating backups |
| `antibodies.py` | Antibody display, search, volume parsing and stock/low-stock logic |
| `mice.py` | Mouse-cage display, search, validation and numbering logic |
| `search.py` | Search across all worksheets |
| `tests/test_inventory.py` | Automated test suite (`unittest`) |

## Installation

Requires Python 3.10+ (developed with 3.13).

```
git clone https://github.com/ludvig-commits/lab-inventory-system.git
cd lab-inventory-system
pip install -r requirements.txt
```

## Data file

The inventory workbook is **not included in this repository**. Place your own `lab_inventory.xlsx` in the project folder (next to `main.py`).

## Running

```
python main.py
```

Optionally use a different workbook:

```
python main.py path\to\other_workbook.xlsx
```

## Tests

```
python -m unittest discover tests
```

The tests work on a fresh copy of the workbook (created in `tests/test_data/`) and verify the original file is never modified (its hash is compared before and after). The suite expects `lab_inventory.xlsx` to be present in the project folder as the source of the copy. It starts the program many times, so the full run takes several minutes; run only one test run at a time, because the runs share `tests/test_data/`.
