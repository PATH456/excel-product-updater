# Excel product price updater

I built this project to help a store update product prices from Excel instead
of editing each product by hand. It matches spreadsheet codes to website
products, checks the prices, and keeps a history of each upload.

The goal is a reusable Django package that other developers can install in an
existing store project, with a review step before staff apply price changes.
**The current version is a standalone demo: it applies valid changes when the
file is uploaded. Package installation and review before applying are planned.**

## What it does

- Reads an Excel file and finds products by code.
- Updates valid prices and leaves problem rows for staff to check.
- Handles duplicate rows and keeps existing prices when duplicates disagree.
- Protects manual edits made while an upload is running.
- Saves the old price, new price, and result for later review.

For example, a product priced at **399** becomes **429** when its spreadsheet
row contains 429. A row with an unknown code is skipped, and a conflicting
price is flagged for review.

## Try the demo

Use Python 3.10–3.14. The demo uses made-up products and needs no store data.

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python manage.py migrate
python manage.py createsuperuser
python manage.py seed_demo
python manage.py runserver --insecure
```

On Windows, use `python -m venv .venv` and activate with
`.venv\Scripts\activate`.

Open <http://127.0.0.1:8000/admin/>, sign in, and choose **Upload prices from
Excel**. Upload [demo_prices.xlsx](examples/demo_prices.xlsx), then open the
results or **Price import history**.

The spreadsheet needs these headers on **row 1**:

| Product Code | Product Name | Price |
| --- | --- | --- |
| DEMO-TV100-A | Demo television | 429 |

The first demo upload produces **2 Updated, 1 Unchanged, 2 Needs review, and
2 Skipped** results. Repeating it may produce more Unchanged results.

The settings and development server are for local use only.

## Screenshots

![Upload an Excel price file](docs/images/upload.png)

![Review saved results after an upload](docs/images/results.png)

Both screenshots use made-up demo data.

## Tests

There are **53 automated tests** checking that:

- Excel files and prices are read correctly.
- Products are matched correctly, including duplicate codes.
- Failed imports undo their price changes.
- Only authorized staff can upload files and view history.
- Manual edits are preserved, and 10,000 rows can be processed correctly.

```bash
python manage.py test tests
```

Tests use a separate test database. The full suite includes a large-file test
and can take around two minutes.

## More details

- [Architecture and spreadsheet rules](docs/architecture.md)
- [Test files, examples, and commands](docs/testing.md)
- [Contributing](CONTRIBUTING.md)
- [MIT license](LICENSE) and [source context](docs/architecture.md#source-and-licensing-context)
