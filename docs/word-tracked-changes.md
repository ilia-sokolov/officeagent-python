# Tracked changes in Word with Python

A supplier proposes a change to the late payment rate. Your colleague has questioned
the liability cap. You need to revise the terms without losing either review.
Word shows your edits under **Legal review** and lets the recipient accept or reject them.

[Original](samples/services-agreement.docx) · [Completed review](outputs/services-agreement-reviewed.docx) · [Payment example](examples/redline.py)

![Payment example in Word showing the 45-day proposal and existing interest rate revision](images/payment.png)

Try the [short payment recipe](recipes/tracked-changes.md) first. The longer review
below leaves payment timing alone and changes the liability cap and contract term.

```bash
pip install officeagent
```

## Get the sample contract

The guide uses a short services agreement that already has a tracked change and a comment from
an earlier review. With your own file, inspect text and revision paths first. Encrypted files are refused.

```python
from urllib.request import urlretrieve

SAMPLES = "https://github.com/ilia-sokolov/officeagent-python/raw/main/docs/samples/"
urlretrieve(SAMPLES + "services-agreement.docx", "services-agreement.docx")
```

## Read the document first

```python
import officeagent

def checked_preview(doc):
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    return report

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

    report = checked_preview(doc)
    for change in report["changes"]:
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

- `preview()` validates the queue. It changes neither the document nor the queue. Check `isValid` before using `changes`.
- `apply()` commits a valid batch in memory and clears the queue. Targets refer to the document at the start of each batch.
- `save_as()` applies pending edits and writes a new copy. Later `save()` calls write to that copy and check whether it changed on disk.
- A rejected batch stays queued. Close and reopen before retrying. Unsaved changes are discarded.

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
    change = checked_preview(doc)["changes"][0]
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
    print(checked_preview(doc)["changes"])
    doc.apply()

    doc.add({"op": "comment", "target": {"kind": "comment", "path": "comment#1"}, "action": "Resolve"})
    print(checked_preview(doc)["changes"])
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

The index starts at zero. Inspect the context before selecting a specific match.

```python
with officeagent.open("services-agreement.docx", track_changes=True, author="Legal review") as doc:
    hits = doc.find("Agreement")
    if hits and hits[0]["context"] == "Master Services Agreement":
        doc.replace("Agreement", "Contract", match=0)
        print(checked_preview(doc))  # discard on close
```

## Turn two plain drafts into a redline

The other side sent back a clean copy with their changes and no tracking. `compare` finds the
differences and returns them as a plan you can apply to your copy as tracked changes.

To try it with the sample, first make a clean copy with every earlier change accepted, and a
"their version" with two edits made directly:

```python
with officeagent.open("services-agreement.docx") as doc:
    doc.add({"op": "revision", "target": {"kind": "revision", "path": "all"}, "action": "Accept"})
    print(checked_preview(doc)["changes"])
    doc.save_as("agreement-ours.docx")

with officeagent.open("agreement-ours.docx") as doc:
    doc.replace("twelve months unless", "twenty-four months unless")
    doc.replace("Northwind Traders Ltd", "Northwind Traders Group plc")
    print(checked_preview(doc)["changes"])
    doc.save_as("agreement-theirs.docx")
```

Then compare them and apply the differences as tracked changes under the other side's name:

```python
with officeagent.open("agreement-ours.docx", track_changes=True, author="Northwind legal") as doc:
    with officeagent.open("agreement-theirs.docx") as revised:
        result = officeagent.compare(doc, revised)
    if not result["isComplete"] or result["plan"] is None:
        raise ValueError(result["diagnostics"])
    if doc.sha256 != result["originalSha256"]:
        raise ValueError("Compare the current original again")
    for operation in result["plan"]["operations"]:
        if operation["op"] == "changeText":
            operation = {**operation, "granularity": "Minimal"}
        doc.add(operation)
    if doc.pending:
        report = doc.preview()
        if not report["isValid"]:
            raise ValueError(report["errors"])
        for change in report["changes"]:
            print(change["before"], "->", change["after"])
        doc.save_as("agreement-redline.docx")
    else:
        print("No changes to mark")
```

```text
Ltd -> Group plc
twelve -> twenty-four
```

Keep the original open through comparison, preview and save. Pending revisions, formatting,
comments or structural differences can prevent a complete plan. Inspect `diagnostics` and stop
if coverage is incomplete. Accepting all prior revisions here only prepares synthetic inputs.
Ask the reviewer how to handle real pending revisions.

[Download the comparison](outputs/agreement-redline.docx) · [Compare your own drafts](recipes/compare-docx.md) · [Operation reference](reference/operations.md)
