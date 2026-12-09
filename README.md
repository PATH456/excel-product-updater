# excel-product-updater

A project to help store staff prepare product price updates from
an Excel spreadsheet, review them, and approve them for the store website.

## Current status

The first working piece is a reusable Django app that adds
`Cập nhật giá từ file Excel` to the Admin dashboard and sidebar, under
`Cập nhật giá sản phẩm`. The entry opens a Vietnamese Excel upload form.
The form accepts a nonempty file with a `.xlsx` extension and confirms receipt.
Reading workbook contents, matching, and database price updates are not
implemented yet. The extension check alone does not verify workbook contents.

Requires Python 3.10+ and Django `>=4.2,<5.3`. The Admin page is checked on
Django 4.2 and 5.2. Your existing Django 4.2 project does not need a Django
upgrade to install this app. Test integration in a development copy first.

The goal is to learn by building one small piece at a time. Add a file or tool
when we need it, understand what it does, and document it here. All project
instructions and notes live in this README.

## Files in this project

- `README.md`: explains the project, decisions, and how to use it as it grows.
- `.gitignore`: tells Git which local files to leave out of commits, such as
  private spreadsheets, passwords, and generated Python files.
- `LICENSE`: contains the project's existing MIT license.
- `pyproject.toml`: defines the locally installable app and its Django dependency.
- `excel_product_updater/`: contains the app, Admin entry, model migrations,
  upload form (`forms.py`), and Vietnamese page template.
- `demo/` and `manage.py`: provide a local Django project for trying the page.
- `tests/`: checks navigation, login, Vietnamese rendering, and file uploads.

Git also keeps a hidden `.git/` directory for version history.

## Try the local Admin page

From the downloaded repository, create an isolated environment and install the app:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -e . "Django>=4.2,<4.3"
python manage.py migrate
python manage.py createsuperuser
python manage.py runserver
```

Open `http://127.0.0.1:8000/admin/`, sign in, and click
`Cập nhật giá từ file Excel`. Choose a `.xlsx` file and click
`Tải lên tệp Excel`. A successful upload shows `Đã nhận tệp` and the filename.
Missing files, empty files, and other filename extensions produce Vietnamese
errors. Uppercase `.XLSX` is accepted; `.xls`, `.xlsm`, and `.csv` are not.
The correct extension is `.xlsx`, not `.xlxs`.

Uploads are handled for the current request only. The app does not save files
to permanent storage, read spreadsheet rows, or change product prices. Django
may use temporary files while receiving uploads. No product database is needed.
The demo uses a local, Git-ignored SQLite database. Its settings are for local
development only and must not be used to deploy a website.

## Add the app to an existing Django project

For your Django 4.2 website, install the app into its development environment
while keeping Django on the 4.2 series:

```bash
python -m pip install /path/to/excel-product-updater "Django>=4.2,<4.3"
```

Then add the app to the website's existing settings:

```python
INSTALLED_APPS = [
    # Existing Django apps, including django.contrib.admin...
    "excel_product_updater",
]

LANGUAGE_CODE = "vi"
```

Keep the website's existing Admin URL configuration. Run
`python manage.py migrate` and restart the website. No additional URL entry or
product field mapping is needed for this first page. Django's normal Admin
setup, including app template discovery (`APP_DIRS = True`), is required.

Anyone who can access Django Admin can see the entry and upload a file. The
tool does not require an additional user or group permission. Django's normal
Admin login and CSRF protection remain in place. This applies to this tool;
it does not change permissions for other parts of the website's Admin.

The initial integration uses Django's default Admin site.

The migrations record model metadata without creating a price update table or
requiring a custom access permission. No existing product models or Admin
templates are modified. The
tool's page renders in Vietnamese; `LANGUAGE_CODE = "vi"` also makes Django's
built-in Admin interface Vietnamese site-wide.

The implementation stays small: `models.py` defines the navigation label,
`admin.py` connects the page to Admin, `forms.py` validates the
uploaded filename and required file, and the HTML template supplies Vietnamese
content. The navigation methods make the entry visible to all Admin users
without an Add link. The only exposed route opens
the page; there are no record-editing routes. The demo and tests are development
aids and are not included in the installed app.

## What we want to build

1. Read a single worksheet from an Excel `.xlsx` file.
2. Check its columns and product rows, explaining any problems.
3. Find existing website products that match the spreadsheet products.
4. Show proposed price changes for staff review.
5. Let the website apply only the changes staff approve.

The Admin entry, page, and upload form are implemented. Next, read and validate
the workbook contents and the three supported columns using made-up data before
implementing product matching or price updates.

## Planned spreadsheet rules

The first version reads only these columns. The supplied spreadsheet contains
all three (`Mã hàng` in column C, `Tên hàng` in column E, and `Giá bán` in column H).
Find columns by their headers rather than fixed positions.

| Column | Meaning |
| --- | --- |
| `Mã hàng` | Product code used to find a matching website product |
| `Tên hàng` | Product name used to find and verify the match |
| `Giá bán` | Selling price to write to the matched website product |

Other spreadsheet columns are ignored for now. Support for them can be added
later as separate features.

- Use valid positive prices. Skip zero-price rows. Report negative or invalid
  prices.
- Use Python's `Decimal` type for money when price handling is implemented.
- Update existing products only. Never create products from the spreadsheet.
- For approved matches, replace only the website product's price with `Giá bán`.
  Do not change names, codes, brands, descriptions, promotions, inventory,
  comparison prices, or price visibility settings.
- Leave absent, unmatched, uncertain, and unapproved products unchanged.
- Show the matched website product, current price, and proposed price before
  saving. Require staff approval.

Required fields, blank values, duplicate handling, price limits, and rounding
still need precise rules as we implement them.

## Planned product matching

Use both `Mã hàng` and `Tên hàng` to find and verify existing website products.
Start by looking for the complete spreadsheet product code in the website
product name, then use the spreadsheet product name to check the candidate.
Ignore capitalization and surrounding whitespace, but preserve punctuation and
model suffixes. For example, `DEMO-FR100-A` must not match `DEMO-FR100-A2`.

Multiple candidates or conflicting product names require review. Never
automatically choose an uncertain match. Full product names do not need to be
identical. The exact name-checking rules still need to be defined and tested
against website products; matching has not been implemented yet.

## Website integration, later

Keep Excel reading, validation, and matching separate from the website. That
Python code should return proposed changes and explanations without writing to
the store database. The website will handle staff access, uploads, previews,
confirmation, and saving.

Notes from the original project brief, not independently checked:

- The website uses Django 4.2, Django REST Framework, and Next.js App Router.
- Product fields include `id`, `name`, `brand`, `model_number`, `price`,
  `description`, and `compare_price`. Model numbers were reported as empty.
- The price field is `DecimalField(max_digits=12, decimal_places=2)`.
- A global `SHOW_PRICES = false` currently hides numeric prices. Updating the
  database alone will not make them visible.
- Price visibility and store promotion features are deferred. No new website
  fields are required by the current price-only scope.

The website will need to keep reviewed changes on the server, detect products
changed since preview, and save approved updates together in a database
transaction. Check existing price display, discount badges, and sorting when
integrating the price update. The current scope updates stored prices only;
changing the global price visibility setting is a separate decision.

The tool is intended for Vietnamese users. All customer-facing and staff-facing
text must be Vietnamese, including every part of the Django Admin workflow:
navigation, page titles, field labels, buttons, upload instructions, validation
errors, matching explanations, preview tables, confirmation messages, and update
results. Do not expose raw English exceptions as user-facing messages.

Use Vietnamese labels such as `Cập nhật giá từ file Excel` for the Admin entry,
`Tải lên tệp Excel` for upload, `Xem trước thay đổi` for preview, and
`Xác nhận cập nhật giá` for confirmation. Keep Vietnamese accents throughout
the interface, including spreadsheet headers such as `Mã hàng`, `Tên hàng`, and
`Giá bán`.

Code identifiers, comments, and project documentation should be English.

## How we will check our work

Use made-up data. As behavior is added, check valid and invalid prices, missing
or duplicate columns and codes, similar product codes, conflicting product names,
and unmatched products. Verify that ignored columns do not change website
fields. Add automated tests when there is
behavior to test. Website approval and database behavior need separate checks
in the website project.

Useful future examples include a valid match with a positive price, ambiguous
matches, a conflicting name, zero, a negative price, and a price containing text.
Importer examples and tests will be added when Excel reading is implemented.

Run the existing Admin tests and Django configuration checks with:

```bash
python manage.py test tests
python manage.py check
python manage.py makemigrations --check --dry-run
```

## Keeping the scope small

Start with one worksheet and one store workflow. Fuzzy matching, creating
products, inventory updates, scheduled imports, complex spreadsheets, and
supporting multiple store platforms are outside the initial scope. Updating
columns other than price is also deferred.

Local packaging is included so developers can install the app into a Django
project. The package has not been published. If we later publish a Python
package, confirm its name first and check that it installs correctly.

Never commit customer spreadsheets, catalog exports, databases, or credentials.
Use `private_data/` for local private files; it is ignored by Git. Review changes
before committing. The ignore rules do not remove files already tracked by Git.
