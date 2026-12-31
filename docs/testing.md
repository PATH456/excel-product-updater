# Testing guide

[Project overview](../README.md) · [Architecture and import rules](architecture.md)

The 53 tests check the outcomes staff depend on: correct prices, understandable
errors, preserved manual edits, and reliable history. Every test has a short
docstring explaining its expected behavior.

## Test organization

| Module | Tests | Focus |
| --- | --- | --- |
| `tests.test_reader` | 13 | Workbook structure, exact-cent prices, code normalization, formulas, and file limits |
| `tests.test_imports` | 22 | Matching, database changes, duplicates, retries, history, rollback, and recovery |
| `tests.test_admin` | 16 | Request handling, permissions, tokens, escaping, and pagination |
| `tests.test_concurrency` | 1 | A real edit through a separate database connection |
| `tests.test_capacity` | 1 | 10,000 rows × 100 populated columns |

Reader tests use `SimpleTestCase` because they do not need database access.
Import and Admin tests use `TestCase` for database isolation. The separate-
connection concurrency test uses `TransactionTestCase` so another connection can
see committed data.

`tests/helpers.py` builds small Excel files in memory. Individual tests choose
only the rows needed for their scenario. The capacity test generates its larger
workbook separately. Synthetic fixtures keep the suite independent of store data.

## Run the checks

From the repository root with the virtual environment activated:

```bash
python manage.py test tests
python manage.py check
python manage.py makemigrations --dry-run --check
git diff --check
```

Django creates and destroys an isolated test database. These commands do not
flush or change the existing development/store database. GitHub Actions runs
system checks, migration consistency checks, and the suite on Python 3.10, 3.12,
and 3.14; the workflow configuration alone is not evidence that each CI run passed.

For faster feedback, run the tests outside the capacity module:

```bash
python manage.py test tests.test_reader tests.test_imports tests.test_admin tests.test_concurrency
```

Run one test when investigating a specific behavior:

```bash
python manage.py test tests.test_imports.ImportTests.test_result_failure_rolls_back_all_product_changes
```

## Representative scenarios

| Scenario | Expected evidence |
| --- | --- |
| Two equivalent codes both propose 200 | One grouped result, both source rows retained, product price becomes 200 |
| Duplicate rows disagree on price | Needs review; existing price stays unchanged |
| A blank product name with valid code and price | Reader accepts it because matching uses the code |
| First upload matches the price; a fresh upload changes it | First result stays Unchanged; second updates the product |
| Saving import results raises an unexpected error | All product changes roll back and the import is marked Failed |
| The same submission ID is sent again | Original import returned; no second application |
| Another connection changes 100 to 150 while an upload proposes 200 | Price remains 150; result requires review |
| View-only staff request upload/history menu URLs | Access denied and workflow links hidden |
| History has 31 imports, one stalled for over an hour | Pages contain 30 and 1 records; stalled import becomes Failed |
| A source cell or filename contains HTML | Results display escaped text |

The two manual-edit tests serve different purposes: the import test injects an
edit at a controlled point, while the concurrency test uses a worker thread and
separate database connection. They are complementary checks.

A Completed import can contain Needs review and Skipped groups. Tests distinguish
whole-import failures from individual row/group validation outcomes.

## Capacity and performance

```bash
python manage.py test tests.test_capacity
```

The test creates 10,000 products and a workbook with 10,000 data rows and 100
populated columns. It verifies that all prices changed, all 10,000 result records
were saved, and compressed/decompressed workbook sizes fit the limits. Runtime
and file sizes are printed during each run.

The local verification after reorganizing this repository passed all 53 tests
in 105.84 seconds. The capacity test recorded 2,261,259 compressed bytes,
32,419,344 decompressed bytes, and 70.46 seconds for the import itself. Django
system checks, migration consistency, and Git whitespace checks also passed.
These timings are machine-dependent observations, not a time-based test assertion.

The workflow removes repeated manual edits, but this repository does not measure
staff time saved. Imports run synchronously, archive validation adds a scan, and
product snapshots read the catalog twice. Split large files for interactive use;
production scaling would need separate measurement and design work.

## Manual demo

1. Run migrations, create a superuser, and run `python manage.py seed_demo`.
2. Start the local server and open **Products** in Admin.
3. Upload `examples/demo_prices.xlsx` through **Upload prices from Excel**.
4. Confirm 100 Unchanged results for the unedited catalog workbook.
5. Open Products to inspect current prices, then revisit the saved import history.
6. Edit a workbook price and upload through a new form to see an Updated result;
   upload again to confirm that it is now Unchanged.

The screenshots in the README are rendered from the actual Admin templates,
using English catalog products and illustrative price changes in a temporary
in-memory database. Regenerate them with `python scripts/create_screenshots.py`
(requires Google Chrome or Chromium). The results table highlights previous and
applied prices. Original spreadsheet values remain saved in the database for
audit purposes and are omitted from the results table.
