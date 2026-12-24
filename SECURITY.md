# Security Policy

## Supported versions

Security fixes are applied to the latest version on the `main` branch.

## Reporting a vulnerability

Please **do not** open a public issue for security problems.

Use GitHub's private vulnerability reporting on this repository
(**Security → Report a vulnerability**) or contact the maintainer through the
GitHub profile at <https://github.com/Amirhadi9900>. Include:

- a short description of the issue and its impact;
- steps to reproduce (use synthetic data);
- the affected Python version and operating system.

Never send real resumes, tracker files, credentials, or other personal data.

## Scope and data handling

Job Hunter is a local command-line tool. It has no server component, no
telemetry, and no built-in analytics. It reads resumes from your machine and
never uploads their contents; search terms and location are sent to job boards
to retrieve postings. Generated reports, CSVs, dashboards, and tracker files
are stored locally in the output folder and are ignored by git by default.

Useful hardening practices:

- Keep resumes and `output/` out of git and out of screenshots you share.
- Treat job postings as untrusted text. Scam, quality, and ghost-job flags are
  heuristics, not guarantees; verify employers before sharing personal data or
  money.
- Open the HTML dashboard locally; it is self-contained and makes no network
  requests unless you click an outbound job link.
- Review `git status` before every commit and push.
