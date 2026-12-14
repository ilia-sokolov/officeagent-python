# Tracked changes in Word with Python

Lawyers, editors and reviewers expect a redline: every edit shown as a tracked change under a
name, so they can accept or reject it in Word. The usual Python library for Word, python-docx,
edits text directly and has no API for tracked changes, so the reviewer cannot see what changed.

This guide uses `officeagent` to revise a contract the way a reviewer would: tracked
replacements, deletions and insertions under your name, comments and replies, accepting earlier
changes, and turning two plain drafts into a redline. Every step shows what it will change
before anything is saved.

```bash
pip install officeagent
```

## Get the sample contract

The guide uses a short services agreement that already has a tracked change and a comment from
an earlier review. Any `.docx` of your own works the same way.

```python
from urllib.request import urlretrieve

SAMPLES = "https://github.com/ilia-sokolov/officeagent-python/raw/main/docs/samples/"
urlretrieve(SAMPLES + "services-agreement.docx", "services-agreement.docx")
```

## Read the document first

```python
import officeagent

with officeagent.open("services-agreement.docx") as doc:
    for paragraph in doc.paragraphs[:11]:
        print(paragraph["styleId"] or "", "|", paragraph["text"][:70])
    for node in doc.nodes:
        if node["kind"] in ("revision", "comment"):
            print(node["path"], node["summary"])
```

```text
Heading1 | Master Services Agreement
Heading2 | 1. Parties
 | This Agreement is made between Northwind Traders Ltd ("the Client") an
...
del#1 del by OfficeAgent, 2026-09-07T15:28:16.0475495Z: 2% above base rate
ins#2 ins by OfficeAgent, 2026-09-07T15:28:16.0475495Z: 3% above base rate
comment#1 Priya Raman: "Is a twelve-month cap acceptable here, or should it be the full contract value?"
```

Opening a document reads it and writes nothing. `doc.nodes` lists what is in it, with the paths
you use to address a comment or a tracked change later.

## Make tracked edits

Open the document with `track_changes=True` and the name the reviewer should see:

```python
with officeagent.open("services-agreement.docx", track_changes=True, author="Legal review") as doc:
    doc.replace("capped at the fees paid", "capped at twice the fees paid")
    doc.delete(", and shall assign a named engagement lead for the duration of this Agreement")
    doc.insert_paragraph_after(
        "capped at the fees paid in the twelve months preceding the claim",
        "Neither party limits its liability for fraud, or for death or personal injury caused by negligence.",
    )
    doc.comment("total liability", "Cap agreed with the supplier on the 3 March call.", author="Legal review")

    for change in doc.preview()["changes"]:     # nothing is written yet
        print(change["verb"], "|", change["before"], "->", change["after"])

    doc.save_as("services-agreement-reviewed.docx")
```

```text
changeText | capped at the fees paid -> capped at twice the fees paid
changeText | , and shall assign a named engagement lead for the duration of this Agreement ->
insert |  -> Neither party limits its liability for fraud, or for death or personal injury caused by negligence.
comment |  -> Cap agreed with the supplier on the 3 March call.
```

A few things to know:

- Edits are queued, then applied together when you call `preview()`, `apply()` or a save. If
  one edit cannot be made, none is, and nothing is written.
- Each edit finds its text in the document as it was opened, so the insertion above can anchor
  on the sentence the first edit changes.
- `save_as` writes a new file and leaves the original as it was. `save()` writes over the
  original, and refuses if the file changed on disk since you opened it.
- Existing tracked changes, comments, styles and numbering are kept.

## Mark only the words that change

A tracked replacement marks the whole old text as deleted and the whole new text as inserted.
For a cleaner redline, ask for the minimal change, so the reviewer sees ~~twelve~~ twenty-four
rather than a retyped sentence:

```python
with officeagent.open("services-agreement-reviewed.docx", track_changes=True, author="Legal review") as doc:
    doc.add({
        "op": "changeText",
        "target": {"find": "continues for twelve months unless"},
        "with": "continues for twenty-four months unless",
        "granularity": "Minimal",
    })
    change = doc.preview()["changes"][0]
    print(change["before"], "->", change["after"])
    doc.save()
```

```text
twelve -> twenty-four
```

`doc.add` queues any operation the engine supports; `replace`, `delete` and `comment` are
shortcuts for the common ones.

## Reply to a comment, resolve it, and accept earlier changes

Comment and revision paths come from `doc.nodes`. A revision can also be addressed by author
(`author:<name>`) or as `all`.

```python
with officeagent.open("services-agreement-reviewed.docx", track_changes=True, author="Legal review") as doc:
    doc.add({"op": "comment", "target": {"kind": "comment", "path": "comment#1"},
             "action": "Reply", "text": "Raised to twice the fees paid; see the tracked change.",
             "author": "Legal review"})
    doc.add({"op": "revision", "target": {"kind": "revision", "path": "author:OfficeAgent"},
             "action": "Accept"})
    doc.apply()

    doc.add({"op": "comment", "target": {"kind": "comment", "path": "comment#1"}, "action": "Resolve"})
    doc.save()
```

Replying to and resolving the same comment are two edits to one place, so they go in two
batches: `apply()` makes the first batch, and the save makes the second. `"action": "Reject"`
rejects a tracked change instead of accepting it.

## When an edit is refused

Errors say what to fix. Text that is not in the document raises `TargetNotFoundError`; text found
more than once raises `AmbiguousTargetError`, which lists each place it was found:

```python
with officeagent.open("services-agreement.docx", track_changes=True, author="Legal review") as doc:
    try:
        doc.replace("Agreement", "Contract")
        doc.apply()
    except officeagent.AmbiguousTargetError as error:
        print(error)
```

```text
The edit was refused and nothing was changed: ambiguous-anchor: Operation 0: "Agreement" matches
5 times, so it is unclear which one to edit. Re-issue the operation with "match": <index>, or use
more surrounding text. Candidates - match 0 (body): …Master Services Agreement…; ...
```

Pass `match=` an index, or `match="all"` to change every occurrence, or use more of the
surrounding text. A refused edit stays queued, so open the document again before the next try.

## Turn two plain drafts into a redline

The other side sent back a clean copy with their changes and no tracking. `compare` finds the
differences and returns them as a plan you can apply to your copy as tracked changes.

To try it with the sample, first make a clean copy with every earlier change accepted, and a
"their version" with two edits made directly:

```python
with officeagent.open("services-agreement.docx") as doc:
    doc.add({"op": "revision", "target": {"kind": "revision", "path": "all"}, "action": "Accept"})
    doc.save_as("agreement-ours.docx")

with officeagent.open("agreement-ours.docx") as doc:
    doc.replace("twelve months unless", "twenty-four months unless")
    doc.replace("Northwind Traders Ltd", "Northwind Traders Group plc")
    doc.save_as("agreement-theirs.docx")
```

Then compare them and apply the differences as tracked changes under the other side's name:

```python
result = officeagent.compare("agreement-ours.docx", "agreement-theirs.docx")

with officeagent.open("agreement-ours.docx", track_changes=True, author="Northwind legal") as doc:
    for operation in result["plan"]["operations"]:
        doc.add({**operation, "granularity": "Minimal"})
    for change in doc.preview()["changes"]:
        print(change["before"], "->", change["after"])
    doc.save_as("agreement-redline.docx")
```

```text
Ltd -> Group plc
twelve -> twenty-four
```

Both documents must have no tracked changes pending; otherwise the result's `isComplete` is
false and its `diagnostics` say why.

## Next

- [Fill a Word template](word-templates.md) for one customer or a whole batch.
- [Give an AI agent these tools with LangChain](langchain.md), with a person approving each
  change before it is saved.
- The [README](../README.md) lists every operation by format.
