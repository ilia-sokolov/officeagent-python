# Support

## Where to ask

| Need | Go to |
| --- | --- |
| How do I...? | [Discussions, Q&A](https://github.com/ilia-sokolov/officeagent-python/discussions/categories/q-a) |
| Something is broken | [A bug report](https://github.com/ilia-sokolov/officeagent-python/issues/new?template=bug.yml) |
| An idea or a missing capability | [Discussions, Ideas](https://github.com/ilia-sokolov/officeagent-python/discussions/categories/ideas) |
| A security problem | [Private vulnerability reporting](SECURITY.md) |

Community support is best effort by one maintainer. Commercial enquiries go to
[contact@dotaction.io](mailto:contact@dotaction.io?subject=officeagent-python).

## Supported versions and platforms

The latest `officeagent` release is supported. It runs on Python 3.10 or later, on Windows,
Linux (glibc 2.27 or later) and macOS 15 or later, on x64 and Arm64: the platforms
`officeagent-engine` publishes wheels for. No .NET runtime and no Microsoft Office are needed.

Each `officeagent` release accepts a range of engine versions; see
[Engines and versions](README.md#engines-and-versions).

## What helps a report

The `officeagent` and `officeagent-engine` versions (`pip show officeagent officeagent-engine`),
your platform, the smallest document that shows the problem (synthetic, never confidential),
the code you ran and the exception with its `code`.
