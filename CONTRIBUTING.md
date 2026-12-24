# Contributing to Job Hunter

Thanks for your interest in improving Job Hunter. Contributions of all sizes are
welcome: bug reports, documentation fixes, new glossary entries, new local job
board connectors, and focused pull requests.

## Before you start

- Search existing issues and pull requests first.
- For a large feature or a new connector, open an issue describing the source,
  its terms/robots policy, and what data it returns before writing a lot of code.
- **Never paste personal data into an issue, discussion, or pull request.**
  Redact resumes, names, email addresses, tracker files, and job-search output.
  Use synthetic examples instead.

## Development setup

```bash
git clone https://github.com/Amirhadi9900/job-hunter.git
cd job-hunter
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

The application code lives in `test_search.py`. Keep changes consistent with
the existing structure and style: small helpers, explicit names, and no new
network dependency without a clear reason.

## Tests

The smoke suite is completely offline:

```bash
python -m unittest discover -s tests -v
```

If you add a source connector, parser, flag rule, or scoring change, add or
update an offline test that does not depend on live job boards. Live searches
change daily and are not used by the automated tests.

## Adding a local job-board connector

1. Write a function with the signature
   `connector(term: str, loc: LocationTarget, limit: int) -> list[dict]`.
2. Return records created with `make_record(...)`, including `source`, `title`,
   `company`, `location`, `date_posted`, `job_url`, `description`,
   `search_term`, and `search_location`.
3. Respect the site's terms of service and `robots.txt`. Reuse `polite_get()`
   for HTML pages, or call a documented public API with `_get_json()`.
4. Register `("Display name", connector)` in `LOCAL_CONNECTORS[country_key]`.
5. Add a unit test using saved/offline HTML or JSON fixtures.

## Adding translations

The built-in `SEARCH_GLOSSARY` near the top of `test_search.py` is a good place
for widely useful terms. For personal or niche vocabulary, keep your own JSON
file and pass it with `--translations`; see `examples/translations.example.json`
and the README. Do not commit personal search profiles unless you intend them to
be public.

## Pull request checklist

- [ ] The change is focused and described clearly.
- [ ] `python -m unittest discover -s tests -v` passes.
- [ ] No resume, tracker file, generated output, local path, credential, or
      other personal data is included in the diff.
- [ ] `git status` shows only the files you intended to change.
- [ ] Documentation is updated when behavior, flags, or output columns change.

## Reporting bugs

Use the GitHub issue tracker. Include the Python version, operating system,
the command you ran (redacting paths if needed), what you expected, and what
happened. Do not attach real resumes or full output archives unless you have
removed all personal information.

For security issues, follow [SECURITY.md](SECURITY.md) instead of opening a
public issue.
