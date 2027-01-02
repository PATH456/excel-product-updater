# Excel product price updater

The retailer has a website showcasing more than **4,000 products and their
prices**. Updating prices meant staff had to open and edit each product
individually, making routine price changes time-consuming.

I built a Django Admin tool that lets staff **upload an Excel price list**. It
reads the spreadsheet, finds matching products by product code, and automatically
updates their prices in the database used by the website. Staff can then review
which prices changed, which stayed the same, and which rows need attention.

This repository is a standalone demonstration of that store workflow using
100 real electronics and appliance products from the local catalog and an English
interface. It includes the importer, saved import history, a reproducible example
workbook, and automated tests.

## See the workflow

1. Sign in to Django Admin and open **Upload prices from Excel**.
2. Upload an Excel workbook with **Product Code**, **Product Name**, and **Price** headers.
3. The importer matches product codes and applies valid price changes.
4. Review the saved results and return to them through **Price import history**.

![Excel upload form in Django Admin](docs/images/upload.png)

![Import results with English product names and highlighted previous and applied prices in VND](docs/images/results.png)

These screenshots show the actual Admin pages with English catalog products.
The results example uses illustrative price changes to show the comparison.

The [demo workbook](examples/demo_prices.xlsx) contains 100 real catalog products
with full English product names, model numbers, and database snapshot prices
in VND. Product codes stay identical to the database for reliable matching;
**Model Number** is separate where the stored code is only part of the model.
HTML entities in product names are decoded for readability.

The workbook includes a filterable table, alternating row colors, frozen headers
and codes, wrapped names, and VND price formatting. Prices are catalog snapshots,
not live retail quotes. After `seed_demo`, an unedited upload produces **100
Unchanged** results. Edit prices to demonstrate updates. Invalid-row and duplicate
scenarios remain covered by the automated tests.

## Run locally

Use Python 3.10–3.14. Dependencies are Django 5.2, openpyxl for Excel files, and
defusedxml for safe XML parsing.

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python manage.py migrate
python manage.py createsuperuser
python manage.py seed_demo
python manage.py runserver --insecure
```

On Windows, create the environment with `python -m venv .venv` and activate it
with `.venv\Scripts\activate`.

Open <http://127.0.0.1:8000/admin/>, sign in, and upload
[examples/demo_prices.xlsx](examples/demo_prices.xlsx).
`seed_demo` creates 100 catalog products and refreshes their English names while
preserving existing prices on later runs. Regenerate the example workbook with
`python scripts/create_example.py`.

The local settings use SQLite, `DEBUG=False`, and a public demo-only secret.
`--insecure` lets the development server serve Admin CSS with debugging disabled.
These settings are for local demonstration; do not expose this server publicly.
No store database, private workbook, or real credentials are needed.

## How it works

```mermaid
flowchart LR
    Admin[Admin upload page] --> Form[Validate file and submission token]
    Form --> Service[Read workbook and match product codes]
    Service --> DB[(Save prices and import results)]
    DB --> Results[Results and import history]
```

| Part | Responsibility |
| --- | --- |
| `demo/` | Runnable Django configuration and Admin URLs |
| `excel_product_updater/admin.py`, `forms.py`, `templates/` | Staff interface, permissions, and upload validation |
| `excel_product_updater/services/excel_prices.py` | Workbook reading, matching, duplicate handling, and transaction logic |
| `excel_product_updater/models.py`, `codes.py` | Products, historical results, and shared code normalization |
| `tests/` | Reader, import, Admin, concurrency, and capacity tests |
| `examples/`, `scripts/` | Catalog workbook and its generator |

The importer uses normalized **product codes**, keeping leading zeros and
suffixes significant. Equal duplicate rows update a product once; conflicting
rows require review. Prices use `Decimal`: `100.0000` is accepted as 100, while
`1.001` is rejected without rounding.

Signed request IDs prevent a repeated submission from applying twice. Product
changes and their results commit in one transaction, and concurrent manual edits
are preserved for review. Invalid rows do not prevent unrelated valid groups
from updating.

See [Architecture and import rules](docs/architecture.md) for the data model,
workbook contract, access control, limits, and recovery behavior.

## How I verify it

The suite contains **53 tests** organized around observable behavior:

| Test file | What it verifies |
| --- | --- |
| [test_reader.py](tests/test_reader.py) | Headers, prices, codes, formulas, corrupt files, and workbook limits |
| [test_imports.py](tests/test_imports.py) | Matching, duplicates, retries, rollback, recovery, and saved history |
| [test_admin.py](tests/test_admin.py) | Upload pages, permissions, CSRF, HTML escaping, and pagination |
| [test_concurrency.py](tests/test_concurrency.py) | A manual edit through a separate connection survives an import |
| [test_capacity.py](tests/test_capacity.py) | 10,000 price updates and result records from a 100-column workbook |

```bash
python manage.py test tests
python manage.py check
python manage.py makemigrations --dry-run --check
```

Tests use an isolated test database. The capacity test is included in the full
suite and can take around two minutes including workbook generation. See the
[testing guide](docs/testing.md) for focused commands, concrete test scenarios,
and performance limits.

## Scope and tradeoffs

The application processes uploads during the web request. It reads the catalog
twice to detect changes, and large workbooks can
make staff wait. The capacity test demonstrates correctness at the documented
limit; it does not establish a production response-time guarantee or measured
staff time savings.

Django Admin supplies the interface and authentication. Import history preserves
old values and source rows so staff can investigate changes after an upload..

## Contributing and license

See [CONTRIBUTING.md](CONTRIBUTING.md) for the development workflow. The project
uses the [MIT license](LICENSE).

<details>
<summary>Source and licensing context</summary>

The repository already has an [MIT license](LICENSE); it is retained verbatim,
with no new ownership claim. The user's store importer and tests were inspected
read-only as requested and informed this implementation's grouping, snapshot,
transaction and audit design. Store-specific product fields, crawler tests,
Vietnamese UI and unrelated features were not brought over. No source-repository
license file was found at its root. Before redistributing substantial adapted
code, the maintainer must confirm they own or have permission to license that
source under this repository's MIT terms. Existing MIT terms here do not grant
rights to someone else's source. The demo catalog includes only product codes,
names, model numbers and prices from the local product database. No credentials,
customer data or audit history are included.

</details>
