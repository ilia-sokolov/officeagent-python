# OfficeAgent Skills for OpenAI

Build from the repository root with `python scripts/package_openai.py`. The output is `dist/officeagent-skills.zip`. Upload only this ZIP to the [OpenAI Plugins dashboard](https://platform.openai.com/plugins) after choosing the verified publisher. This package has its own version. Increase it when submitting a changed ZIP. Keep MCP distribution separate because the [submission guide](https://developers.openai.com/plugins/deploy/submission) currently excludes adding a server to an existing skills-only listing.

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
