# Security policy

## Supported versions

Security fixes are released for the latest published version of `officeagent` only. While the
package is 0.x, a minor version may change the API, so the supported way to receive a fix is to
upgrade to the latest release.

| Version | Security support |
| --- | --- |
| 0.1.x | Supported |

The document processing itself happens in the OfficeAgent engine (`officeagent-engine`), which
has its own [security policy](https://github.com/ilia-sokolov/OfficeAgent.NET/security/policy).
A problem in how a document is read, validated or written is usually an engine issue; report it
there, or here if you are not sure.

## Protected content

The engine does not decrypt. A file protected by a sensitivity label or a password is refused
with `encrypted-document`, and a macro-enabled file with `macro-enabled-document`. Both raise
`UnsupportedFileError` before anything is changed.

## Report a vulnerability privately

Use [GitHub private vulnerability reporting](https://github.com/ilia-sokolov/officeagent-python/security/advisories/new).
If that route is unavailable, email [contact@dotaction.io](mailto:contact@dotaction.io?subject=officeagent-python%20security%20report).
Do not include a confidential document, credential or access token. A minimal synthetic
document and the exact `officeagent` and `officeagent-engine` versions are usually enough to
reproduce a problem.

Include the affected versions, platform, document format, impact, reproduction steps and any
known workaround. Please allow coordinated remediation before public disclosure. Reports are
handled in English.

Reports are triaged by the project maintainer, Ilia Sokolov, who owns these targets:

| Step | Target |
| --- | --- |
| Acknowledge a complete report | Within three business days |
| Initial assessment | Within seven business days |
| Status update while a confirmed report is unresolved | At least every fourteen days |

These are the maintainer's targets, not a contractual service level. The project has one
maintainer and no backup responder; if a target is missed, the report is still handled, and the
delay is stated in the next update.

## Security boundary

`officeagent` starts the engine as a child process on the same machine and talks to it over
stdin and stdout; it opens no network port. The engine reads and writes only the paths the
calling code passes, with the permissions of the calling process. It does not make an untrusted
document safe to open in Office, and it does not scan for malware. Code that passes paths from
an untrusted source must decide which paths that source may touch.

## Release security

Pull requests and pushes to `main` test on Ubuntu, Windows and macOS. Releases are built in
GitHub Actions and published to PyPI through trusted publishing, with PyPI's attestations; no
long-lived publishing token exists.
