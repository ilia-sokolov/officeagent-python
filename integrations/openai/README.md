# OfficeAgent Skills for OpenAI

[Install from GitHub with Codex](../../docs/skills.md#install-with-codex) to use the eight Python workflows and their selection guide. No MCP server is bundled.

## Update the marketplace

Edit the sources in `skills/` and `integrations/openai/`. Bump the plugin version in `plugin.json` here when the installed contents change. The plugin and Python package have independent versions.

From the repository root, run

```sh
python scripts/package_openai.py --sync-marketplace
python scripts/package_openai.py --check-marketplace
```

Commit the generated files in `.agents/plugins/officeagent-skills/` with the source changes. Codex loads the directory directly from the Git snapshot. CI checks it against the files in `dist/officeagent-skills.zip`. Review unexpected files manually. The generator never removes them. Keep private documents outside the installable tree.

To test a branch, use a fresh Codex profile outside the checkout and add the repository with `--ref BRANCH` before installing the plugin. The [OpenAI Plugins dashboard](https://platform.openai.com/plugins) is a separate distribution channel. Check eligibility before uploading a ZIP there.

## Review checklist

Use a fresh folder with Python 3.10+ and `officeagent`. Each bundled workflow includes a sample command and expected output. Run the scripts on copies of the fictional assets. Check that the first run writes no document. Only approve the intended changes. Verify the copy in the relevant Office application.

| Request | Expected result |
| --- | --- |
| Compare the sample clean drafts | A redline for the company name and term |
| Reply to the liability comment | A child reply with the thread still open |
| Create quotes for the CSV orders | Two files with two line items and one respectively |
| Edit the Excel discount formula | A stored formula and an explicit recalculation step |
| Update the presentation from the workbook | Q4 Revenue 52.5 and Target 52 in the native chart |
| Use a stale approval or a changed source | Stop for a fresh preview |
| Use an unverified formula cell for chart data | Reject the input |
| Edit a managed file without its connection | Explain missing access |

The skills operate on files the host makes available. Plans and previews can contain sensitive text. Keep them within the authorised workspace. The scripts do not send files to the publisher. The host's own policies govern what it shares with the model. Check the listing, identity and dashboard findings before requesting public review.
