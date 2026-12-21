# OfficeAgent for Python in Claude Code

The root marketplace points to `plugins/officeagent-python`. The GitHub plugin includes the same scripts, assets and routing guide as the Codex bundle. [Try it locally](../../docs/skills.md#install-with-claude-code).

## Prepare a directory submission

Use the repository subdirectory `integrations/anthropic/review` for the guidance-only candidate. It contains nine Markdown skills, the MIT license, an icon and a Claude manifest. It assumes OfficeAgent for Python is already available. The included instructions describe the direct API. The GitHub distribution adds the runnable helpers and synthetic files. Never advertise those helpers as bundled in the directory edition.

Suggested listing text

> Review Word contracts with tracked changes, generate quotes from a template, update Excel inputs and refresh editable PowerPoint charts. Work on local copies with OfficeAgent for Python. Preview the changes, check the intended scope and verify the saved result.

Example requests

- Compare my clean Word drafts and flag any changes that cannot be represented.
- Preview a discount formula update and tell me whether the total is current.
- Refresh the editable sales chart from my verified Excel values.

[Privacy policy](../../PRIVACY.md) · [Support](../../SUPPORT.md)

## Release checks

For a directory release, bump the version in `integrations/anthropic/directory.json`. Its local Python guide lives in `integrations/anthropic/workflows.md`. Keep the API notes in `scripts/package_claude.py` limited to authorised local copies.

For a GitHub marketplace release, bump `integrations/anthropic/plugin.json`. The marketplace shares its routing guide with Codex in `integrations/openai/workflows.md`. Both editions use task descriptions from `skills/`. Regenerate and review both trees.

```sh
python scripts/package_claude.py --sync
python scripts/package_claude.py
claude plugin validate . --strict
claude plugin validate plugins/officeagent-python --strict
claude plugin validate integrations/anthropic/review --strict
```

Test the user-facing install, task activation, update and removal in a clean profile. Review the exact public commit, listing and directory rules before submitting. Local validation does not establish directory acceptance.
