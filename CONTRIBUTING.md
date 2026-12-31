# Contributing

Keep this a small standalone Django Admin application. Read [the architecture guide](docs/architecture.md) for the input,
transaction, and retry rules before changing behavior. See [the testing guide](docs/testing.md)
for focused test commands and regression scenarios.

1. Create a branch and install `requirements.txt` in a virtual environment.
2. Use synthetic products/workbooks for tests. The bundled 100-product demo
   catalog is an explicitly requested exception. Never commit databases, unrelated
   catalog exports, `.env` files, credentials, media or customer information.
3. Keep interface text, comments, tests and documentation in English.
4. Add meaningful regression tests for behavior changes. Use Django's isolated
   test database; do not point tests at development or store databases.
5. For model changes run `python manage.py makemigrations` and include migrations.
6. Run `python manage.py test tests`, `python manage.py check`,
   `python manage.py makemigrations --dry-run --check`, and `git diff --check`.
7. Explain the problem, resulting behavior, verification and remaining limits in
   your pull request. Avoid unrelated refactoring or extra dependencies.

Product code changes must use normal model validation/save paths. Bulk code
writes bypass normalization. Keep immutable history snapshots separate from
current product state. Do not remove transactional audit writes, the pending
state recovery fence, or unchanged-product write avoidance without replacing
their guarantees and tests.

The example workbook uses the bundled catalog snapshot and is reproducible with
`python scripts/create_example.py`. Other spreadsheets stay ignored by Git.
Confirm licensing permission for any contributed/adapted third-party code;
see the README's provenance note and existing MIT license.
