# Contributing

Thanks for helping. This repository is the Python library; the engine that reads and writes the
documents is [OfficeAgent.NET](https://github.com/ilia-sokolov/OfficeAgent.NET). A change to
what a format supports, or to how a document is edited, belongs there.

## Claiming an issue

Comment on the issue before you start, so two people do not work on the same thing. One issue
per pull request. For anything that changes the public API, open or join a Discussion first.

## Local setup

```bash
python -m venv .venv
. .venv/bin/activate            # Windows: .venv\Scripts\activate
python -m pip install -e . pytest
```

`pip install -e .` brings `officeagent-engine` for your platform. To test against an engine you
built from OfficeAgent.NET instead, set `OFFICEAGENT_ENGINE` to its executable.

```bash
python -m pytest
python scripts/generate_contract.py --check
```

The engine tests are skipped when no engine is installed.

## The contract

`contract/library-contract.json` is a copy of the engine's `docs/library-contract.json` for the
engine version this package targets. `src/officeagent/_contract.py` is generated from it:

```bash
python scripts/generate_contract.py
```

Never edit `_contract.py` by hand; CI fails when it differs from the generated file. A new
contract version is a deliberate change: update the copy, regenerate, adjust the client and the
`officeagent-engine` range in `pyproject.toml`, and say so in the changelog.

## Style

- Python 3.10 or later, standard library only at runtime. The engine is the one dependency.
- Public functions and classes have type hints and a docstring.
- A bug fix comes with a test that fails without it.
- Keep user-facing text plain: say what happened and what to do next.

## Licence

By contributing you agree that your contribution is licensed under the [MIT licence](LICENSE).
