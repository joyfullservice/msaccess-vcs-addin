# Security Policy

## Supported versions

Security fixes are provided for the
[latest stable release](https://github.com/joyfullservice/msaccess-vcs-addin/releases/latest).
We do not backport security fixes to older versions. We encourage you to keep
your installation up to date.

Reports affecting development versions are also welcome.

Download the add-in only from this repository's
[Releases](https://github.com/joyfullservice/msaccess-vcs-addin/releases) page,
or build it from source yourself.

## Reporting a vulnerability

**Please do not report a vulnerability in a public issue, discussion, or pull
request.** Report it privately through GitHub instead:

**[Report a vulnerability](https://github.com/joyfullservice/msaccess-vcs-addin/security/advisories/new)**

You need a GitHub account. Reports submitted through GitHub's private
vulnerability reporting feature are not publicly visible.

If you are unsure whether something constitutes a vulnerability, please report
it privately. We would rather receive a report in confidence than have
sensitive details disclosed publicly.

Please include:

- The add-in version, the Access version and bitness (32 or 64-bit), and the
  Windows version
- What an attacker could do, and what access they would need first
- Steps to reproduce it, with a small sample database or source folder if you can
- Any workaround you know of

Remove private information first, including table data, server names, passwords,
and connection strings.

## What to expect

This project is maintained on a volunteer basis. We aim to acknowledge security
reports within seven days.

We prioritize confirmed vulnerabilities based on their severity and potential
impact. Where appropriate, we will publish a GitHub Security Advisory describing
the vulnerability, affected versions, and available fixes or mitigations.

We welcome coordinated disclosure and are happy to credit reporters with their
permission.

## What counts as a vulnerability

The add-in runs inside Microsoft Access with the permissions of the person using
it, and building a database from source runs code from those source files. Treat
source files from someone else as you would treat a database from them: review
them before you build.

Examples of what to report privately:

- A source file that makes the add-in write or delete files outside the folders
  it is meant to use
- Code from a source folder running during an operation that should not run it
- A connection string or password written to exported source files when the
  options say it should be kept in `.env`
- An automation (MCP) request that gets past a permission that is turned off
- An installation that trusts more locations than the add-in needs

The following behaviors are expected by design and, by themselves, are not
considered vulnerabilities:

- Code running because you built a database from untrusted source files,
  including the hooks that run before or after a build, merge, or export
- An automation permission doing what it describes after you turn it on
- Sensitive table data appearing in source files because you chose to export
  that table's data

Ordinary bugs, including failed builds and incorrect exports, belong in
[Issues](https://github.com/joyfullservice/msaccess-vcs-addin/issues).

For problems in related software:

- **MCP server:** report privately in the
  [msaccess-vcs-mcp](https://github.com/joyfullservice/msaccess-vcs-mcp/security/advisories/new)
  repository.
- **Microsoft Access, Office, or Windows:** report to the
  [Microsoft Security Response Center](https://msrc.microsoft.com/).

## More information for security reviews

- [Security Considerations](https://github.com/joyfullservice/msaccess-vcs-addin/wiki/Security-Considerations):
  required Trust Center settings, file and registry access, telemetry, and
  library references
- [MCP and Automation](https://github.com/joyfullservice/msaccess-vcs-addin/wiki/MCP-and-Automation):
  what automation can do, and the permissions that control it
