# Excel product price updater

A standalone Django application for staff to update product prices from `.xlsx`
spreadsheets. Django Admin is the complete interface: manage products, upload
prices, inspect every outcome, and revisit persistent import history. The
application uses SQLite and synthetic demonstration data. All interface text,
spreadsheet headers, and documentation are English.

There is no separate frontend, API, crawler, preview approval stage, currency
conversion, or background worker. Valid, unambiguous groups apply immediately;
row errors leave unrelated valid groups free to update.

## Local setup

Use Python 3.10–3.14 and Django 5.2 LTS. Prefer a currently maintained Python
version for new installations, such as Python 3.12 or 3.14. Django 5.2 receives
extended support through April 2028 and supports these Python versions; see the
[Django release notes](https://docs.djangoproject.com/en/5.2/releases/5.2/).
Dependencies are Django, openpyxl, and defusedxml (safe XML parsing).

From the repository root on Linux/macOS:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python manage.py migrate
python manage.py createsuperuser
python manage.py seed_demo
python manage.py runserver --insecure
```

On Windows, activate with `.venv\Scripts\activate` and use `python` to create
the virtual environment. Open <http://127.0.0.1:8000/admin/> and sign in.

1. Open **Products**. Add or edit products as needed.
2. Under **Product price management**, open **Upload prices from Excel**.
3. Choose [examples/demo_prices.xlsx](examples/demo_prices.xlsx) and submit.
4. Inspect the summary and all results, including skipped rows, across pages.
5. Follow **Price import history** to revisit any import. **Products** shows
   current prices; result pages show historical imported or proposed prices.

`seed_demo` creates four made-up products without duplicates. Repeating it
preserves existing prices and names. The example's first upload after seeding
produces 2 Updated, 1 Unchanged, 2 Needs review, and 2 Skipped grouped results
from 8 source rows. A later upload may have more Unchanged results.
Regenerate the example with:

```bash
python scripts/create_example.py
```

No store database or private workbook is needed. The old ignored
`demo.sqlite3`, if present, is left untouched. The standalone application uses
`db.sqlite3`, which is also ignored. The existing migration history is retained;
migration `0003` replaces the old tableless navigation entry with real models.

These settings are for local use: `DEBUG=False`, a public local-only secret,
loopback hosts and SQLite. No `.env` file or real credentials are necessary.
Use `runserver --insecure` for local testing so Django serves Admin CSS and
JavaScript with debugging disabled. This flag is only for the development
server. Do not expose the development server publicly. Deployment configuration is
outside this project's scope.

## Access control

Use Django's built-in users and groups. A user must be active staff and have
`excel_product_updater.change_product` to upload prices or view import history
and results. Superusers have this permission automatically. Grant the Product
view/add/delete permissions separately as appropriate. Users with only the view
permission can browse products but cannot import or inspect audit history.
The Admin dashboard and sidebar show **Products**, **Upload prices from Excel**,
and **Price import history** together under **Product price management**.
The workflow entries use proxy model registrations, share the existing product
and import tables, and expose no record editing routes of their own.

Upload forms require CSRF tokens. Spreadsheet values and filenames are escaped
by Django templates. Upload submission IDs are signed, tied to the uploader, and
valid for one hour. No custom authentication is used.

## Workbook contract

Only standard, unencrypted `.xlsx` files are supported. The importer validates
the ZIP/XML contents and rejects macro-enabled workbooks even if renamed.
The **first worksheet** supplies data; later worksheets are ignored for price
updates but still undergo archive and physical dimension safety checks.

All three headers must appear on one row within the first 25 rows:

| Header | Meaning |
| --- | --- |
| Product Code | Exact match after the normalization below |
| Product Name | Source context saved for troubleshooting; never fuzzy matched |
| Price | Proposed stored price |

Header matching ignores case, trims whitespace, and collapses repeated
whitespace. Columns can be reordered and extra columns are allowed. Duplicate
required headers in the header search region are rejected, as are missing
headers. Data starts immediately after the header row. Entirely blank rows are
ignored; a row with only an extra-column value is not blank and requires review
for its missing code. Blank rows still consume the physical row budget.

Original selected cell values, Excel cell types, and worksheet row numbers are
saved for every processed row. Values are saved as strings for JSON safety;
extra-column values and the uploaded workbook itself are not retained. Numeric
cell display formats are not used. This means a numeric code displayed as
`00123` still has the underlying code `123`.

### Product codes

A code is normalized by uppercasing, removing all Unicode whitespace and
removing ASCII hyphens (`-`). Other punctuation and suffixes are preserved.
For example, ` demo-tv100-a ` and `DEMO TV100 A` match `DEMOTV100A`;
`DEMO-TV100-A2` is distinct. Slashes, periods, parentheses and non-ASCII dashes
remain meaningful. No transliteration or fuzzy matching is performed.

Product codes are required, at most 100 characters on the product model, and
unique by a stored normalized key. Admin validates collisions and the database
has a unique constraint. Normal creation and `save()` compute that key.
Do not use `bulk_create()` or `QuerySet.update()` to change codes in application
code: they bypass model normalization. The importer independently groups actual
stored codes, so legacy/raw inconsistent data that produces multiple matches
requires review rather than selecting a product arbitrarily.

**Store codes with leading zeros as text in Excel.** Text `00123` and `123`
are different codes. Integer numeric codes are accepted; fractions, boolean
codes and dates are rejected. Formulas in code or price cells require review.
Copy and use **Paste Special → Values** before uploading. Formula evaluation is
never performed. Product names are context only, including when they differ
from the stored name.

### Prices

This app uses one unit of money chosen by its operator, without a currency
field or conversion. Prices are stored as `Decimal`, with two decimal places,
from **0 through 9999999999.99**. Positive prices can update products. Zero
prices are **Skipped** to avoid accidentally making a product free; authorized
manual Admin edits can explicitly set a price to zero.

Numeric Excel cells use their underlying numeric value, regardless of display
formatting. Numeric values must fit the range and represent exact cents; no
rounding is applied. Python converts the numeric value's decimal string into
`Decimal`; price calculations do not use floating-point arithmetic.

Text prices must be unsigned digits with an optional decimal point followed by
one or two decimal digits. Surrounding whitespace is ignored. Use `15000`,
`15000.0`, or `15000.00`. Do not use commas, grouping spaces, currency symbols,
exponents, or thousands separators. **Text `15.000` is rejected**, because it
may mean fifteen thousand. Even redundant third/fourth fractional digits in
text are rejected. An underlying numeric value of `15` displayed as `15.000`
is accepted as fifteen. Set the actual Excel numeric value deliberately.

Negative, missing, nonnumeric, nonfinite and excessive-precision prices require
review. They never silently round or overwrite an existing price.

## Groups, outcomes, and history

Rows with the same normalized code form one group. Every source row remains
in that group's result. Each missing-code row gets a separate result.
Counts always describe **groups**, not spreadsheet rows.

| Situation | Outcome | Behavior |
| --- | --- | --- |
| Exactly one product, valid positive price differs | Updated | Apply once |
| Exactly one product, price already equal | Unchanged | Record history; no product write or timestamp change |
| Equal positive duplicate prices, all rows valid | Updated or Unchanged | One result and at most one write; preserve every source row |
| Conflicting duplicates, any invalid duplicate, or any zero in a duplicate group | Needs review | Block the entire group, including equal zero duplicates |
| Missing code, invalid code or price, formula, ambiguous database match | Needs review | Keep existing prices |
| Unknown code with otherwise valid positive price | Skipped | Explain the missing match; do not create a product |
| Single zero-price row | Skipped | Keep existing price |
| Product changes during processing | Needs review | Preserve the concurrent edit; upload again after review |

Validation errors take priority over matching: an unknown code with an invalid
price requires review. A valid source price is retained as a proposed price
where available, even for skipped/review results. Conflicting duplicate prices
have no single proposed price; inspect each source row.

An import stores uploader reference and username snapshot, original filename,
worksheet, start/finish timestamps, status, grouped outcome counts, and a safe
failure message. A result stores product reference, product code/name snapshots
(or source context when unmatched), source rows, previous price, proposed/applied
price, outcome and explanation. Import history has 30 imports per page; results
have 50 groups per page and include **all four outcomes**. Empty counts on a
failed import mean no successful results were committed.

Deleting a product or user sets its audit reference to null. Snapshots remain.
Historical imported prices do not change when a later import or manual edit
changes the product's current price. Imports are not editable/deletable through
the Admin interface. Database operators can still alter/delete records; this is
an application audit trail, not tamper-proof accounting storage.

## Data flow and reliability

`forms.py` validates the upload envelope and signed submission ID.
`services/excel_prices.py` then:

1. Creates a persistent Processing import identified by that submission UUID.
2. Takes a product snapshot without acquiring write locks.
3. Checks archive limits and worksheet coordinates, parses the first sheet,
   validates prices/codes, and groups/classifies rows.
4. Starts a transaction and writes the pending import row first. On SQLite this
   acquires the write lock before rereading products; `select_for_update()` alone
   would not lock SQLite rows.
5. Rechecks the full candidate snapshots for accepted groups, including product
   IDs, code, name, price, and modification timestamp. Changes, deletion, or new
   ambiguity require review. Changed accepted prices also use a conditional
   update against the original snapshot. Unchanged results never issue an update.
6. Saves all result records, outcome counts and Completed status in the same
   transaction as product changes.

Ordinary row errors do not stop other groups. An unexpected application/audit
failure rolls back **all product changes and results for that import**. A
separate update retains the failed import when the database is available.
Unexpected exceptions are logged server-side with the import ID; staff get a
safe explanation without internal exception details. Workbook validation errors
are safe English messages. A storage outage can prevent even the failure marker
from saving; recovery is available once the database returns.

The pre-parse snapshot, locked recheck, and conditional write cover different
parts of the race: edits while parsing, ambiguity/deletion after classification,
and a final changed-row guard. They are deliberately retained from the source
approach. Normal SQLite writes serialize during application. The supported
concurrency contract is this SQLite application; porting to another database
requires reviewing transaction isolation and testing concurrent code creation.
A manual edit committed before the initial snapshot is treated as the starting
price; an edit committed after this import may intentionally replace its price.

### Retry and interruption recovery

A double click or POST retry with the same valid signed token returns the same
import, whether Processing, Completed, or Failed. It never reprocesses it or
reapplies its prices. Refresh the result page to check a Processing submission.
Tokens expire after one hour and cannot be used by another user.

Opening a **new upload page** creates a new token. Uploading even the exact same
workbook through that page is an intentional new import, using current product
prices and producing new history. Failed workbooks are not stored; correct and
upload them again through a new page.

Pending imports older than one hour are marked Failed on uploads and history /
result visits. Recovery also has a command:

```bash
python manage.py recover_price_imports
```

Interrupted parse work has made no price changes. An interrupted apply
transaction rolls back on connection/process termination. Completion is atomic,
so a committed import is already marked Completed. Recovery uses a conditional
pending-state update, and the original worker checks this state in its apply
transaction: it cannot later apply a recovered submission. One hour is a simple
lease for this synchronous local app, not a background-job heartbeat. An active
request taking longer than an hour may be expired by another request; open a
new upload page after investigating the delay.

### Limits and measured capacity

| Limit | Value |
| --- | --- |
| Compressed upload | 5 MiB |
| Total declared decompressed ZIP member sizes | 50 MiB |
| ZIP entries | 2000 |
| Columns on any worksheet | 100 (A–CV), checked from actual XML cells |
| Header search | First 25 rows on the first worksheet |
| Data row span after headers | 10000, including blanks |
| Physical row coordinate on any worksheet | At most 10025 |

The ZIP/XML inspection prevents forged worksheet dimensions from hiding
out-of-bounds cells. defusedxml rejects unsafe XML entities. Compressed files
are not extracted to disk; raw uploads are not retained. Django spools payloads
above 1 MiB to temporary storage. The 5 MiB application limit is checked after
Django receives the upload; a future deployment must also bound request size at
its HTTP server. These limits reduce resource abuse but are not a guarantee
against every hostile document or memory pattern.

The capacity test generates 10000 products and a synthetic workbook with 10000
data rows × 100 populated columns, applies all 10000 changes, and verifies all
10000 audit records in an isolated SQLite test database. Its file sizes and
import time are printed on every run. One local Python 3.10 / Django 5.2.20 /
openpyxl 3.1.5 run used 2261257 compressed bytes and 32419344 decompressed bytes,
and took **63.70 seconds** to import (the complete 46-test suite took 91.35 seconds,
including setup and workbook generation). The upper bound can be slow for a synchronous request;
split large files for interactive use. These measurements are
machine-dependent, not a service-level guarantee. Shared strings, unusually
large cells, and concurrent users can increase memory/time. Parsing scans
worksheet XML before openpyxl parsing, trading an extra pass for reliable bounds.
Product snapshots scan the catalog twice; this intentionally simple approach is
suited to a small catalog, rather than millions of products.

## Repository structure

- `manage.py`, `demo/settings.py`, `demo/urls.py`: standalone local Django project.
  The directory name `demo` is retained to avoid unnecessary project churn.
- `excel_product_updater/models.py`, `codes.py`: products, import history, and
  shared code normalization.
- `excel_product_updater/services/excel_prices.py`: bounded parsing, validation,
  grouping, transactions and recovery, independent of HTTP.
- `excel_product_updater/forms.py`, `admin.py`, `templates/`: signed upload form,
  permission checks, Admin navigation and paginated results.
- `excel_product_updater/migrations/`: versioned schema and prior navigation
  metadata. Historical tableless navigation labels were translated to English;
  their model names and migration dependencies are preserved. Migrations contain
  no business data.
- `excel_product_updater/management/commands/`: demo seeding and recovery.
- `tests/`: parser, service, Admin/security and full-capacity regression tests.
- `examples/`, `scripts/create_example.py`: reproducible synthetic workbook.
- `.github/workflows/tests.yml`: checks/tests on Python 3.10, 3.12 and 3.14.

## Tests and checks

```bash
source .venv/bin/activate
python manage.py test tests
python manage.py check
python manage.py makemigrations --dry-run --check
```

Tests create and destroy their own test database. They do not migrate, flush,
or modify an existing development/store database. The capacity test is included
in the normal suite; run only that measurement with:

```bash
python manage.py test tests.test_capacity
```

The suite covers matching, normalization, leading zeros, suffixes, duplicate
groups, prices, formulas, header placement, corrupt and oversized files,
worksheet limits, unchanged-write avoidance, rollback, submission retries,
concurrent-edit detection, interruption recovery, permissions, CSRF, escaping,
pagination, history retention and demo idempotency. The local verification run passed all **46 tests**, system checks, migration
consistency checks, dependency checks and whitespace checks. It uses Python 3.10; the other matrix versions are configured for CI and are not
claimed as locally tested.

## Scope, contributions and license

See [CONTRIBUTING.md](CONTRIBUTING.md) for the small-change workflow. No remote
push, deployment, publication or repository visibility changes are part of setup.

The repository already has an [MIT license](LICENSE); it is retained verbatim,
with no new ownership claim. The user's store importer and tests were inspected
read-only as requested and informed this implementation's grouping, snapshot,
transaction and audit design. Store-specific product fields, crawler tests,
Vietnamese UI and unrelated features were not brought over. No source-repository
license file was found at its root. Before redistributing substantial adapted
code, the maintainer must confirm they own or have permission to license that
source under this repository's MIT terms. Existing MIT terms here do not grant
rights to someone else's source. No store database, secrets, media, customer
data or identifying audit history was copied.

For an interview: “I built a Django Admin workflow that validates Excel price
files, groups normalized product codes and updates only unambiguous products.
Each import has persistent row-level evidence grouped by code. I used Decimal
validation, signed submission IDs and an atomic transaction to prevent unsafe
prices, duplicate application and partial audit history. I also recheck product
snapshots so a manual edit made during processing requires review.”
