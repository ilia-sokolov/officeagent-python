# Let a LangChain agent edit Word documents, with a person approving each change

An agent that edits contracts or reports needs two things a chat answer does not: its changes
must land in the real file without breaking it, and a person must see exactly what will change
before it is saved. This recipe gives a LangChain agent two tools built on `officeagent`, and
pauses before every save to show the reviewer the engine's own preview of the edits, not the
model's description of them.

The agent's edits are saved as tracked changes under its own name, so the document's owner can
still accept or reject each one in Word.

```bash
pip install officeagent langchain langchain-anthropic
```

It uses LangChain 1.x (`create_agent` and its human-in-the-loop middleware). Any chat model
with tool calling works; the example uses Claude.

## Get the sample contract

```python
from urllib.request import urlretrieve

SAMPLES = "https://github.com/ilia-sokolov/officeagent-python/raw/main/docs/samples/"
urlretrieve(SAMPLES + "services-agreement.docx", "services-agreement.docx")
```

## The tools

`read_document` gives the agent the text. `save_tracked_changes` takes a list of edits, each
finding exact text and either replacing it or commenting on it, and saves them to a copy as
tracked changes. If any edit cannot be made, nothing is saved and the tool returns the reason,
for example text found more than once with the places it was found, so the model can correct
its next call.

```python
from typing import Optional

import officeagent
from langchain.tools import tool
from pydantic import BaseModel, Field

AUTHOR = "Contract assistant"


class Edit(BaseModel):
    find: str = Field(description="Exact text from the document, long enough to be found only once")
    replace_with: Optional[str] = Field(None, description="The new text; an empty string deletes the found text")
    comment: Optional[str] = Field(None, description="A comment on the found text, instead of replacing it")


def queue(doc, edits):
    for edit in map(Edit.model_validate, edits):
        if edit.comment:
            doc.comment(edit.find, edit.comment, author=AUTHOR)
        else:
            doc.replace(edit.find, edit.replace_with or "")


@tool
def read_document(path: str) -> str:
    """Read a Word document. Returns one line per paragraph, with its style."""
    with officeagent.open(path) as doc:
        return "\n".join(f'[{p["styleId"] or "Normal"}] {p["text"]}' for p in doc.paragraphs)


@tool
def save_tracked_changes(path: str, edits: list[Edit], output_path: str) -> str:
    """Save edits to a copy of a Word document as tracked changes and comments.

    Each edit finds exact text from read_document and either replaces it or comments on it.
    All edits are made or none is. The original file is not changed.
    """
    try:
        with officeagent.open(path, track_changes=True, author=AUTHOR) as doc:
            queue(doc, edits)
            changes = doc.preview()["changes"]
            doc.save_as(output_path)
    except officeagent.OfficeAgentError as error:
        return f"Nothing was saved. {error}"
    return f"Saved {len(changes)} change(s) to {output_path}."
```

## What the reviewer sees

Before `save_tracked_changes` runs, the agent stops and shows the reviewer a description of
the call. Instead of the raw arguments, `show_preview` asks the engine what the edits would do
to the document, without saving anything:

```python
def show_preview(tool_call, state, runtime) -> str:
    args = tool_call["args"]
    with officeagent.open(args["path"], track_changes=True, author=AUTHOR) as doc:
        queue(doc, args["edits"])
        report = doc.preview()
    if not report["isValid"]:
        return "These edits would be refused:\n" + "\n".join(e["message"] for e in report["errors"])
    lines = [f'- {c["verb"]}: "{c["before"]}" -> "{c["after"]}"' for c in report["changes"]]
    return f'Save {len(lines)} tracked change(s) to {args["output_path"]}?\n' + "\n".join(lines)
```

## The agent

```python
from langchain.agents import create_agent
from langchain.agents.middleware import HumanInTheLoopMiddleware
from langchain.chat_models import init_chat_model
from langgraph.checkpoint.memory import InMemorySaver

model = init_chat_model("anthropic:claude-sonnet-5-5")   # needs ANTHROPIC_API_KEY

agent = create_agent(
    model,
    tools=[read_document, save_tracked_changes],
    system_prompt="You review contracts. Read the document first, then save your edits as tracked changes.",
    middleware=[HumanInTheLoopMiddleware(interrupt_on={
        "save_tracked_changes": {"allowed_decisions": ["approve", "reject"], "description": show_preview},
    })],
    checkpointer=InMemorySaver(),
)
```

Only `save_tracked_changes` waits for approval; reading runs freely. The checkpointer keeps the
conversation while the agent waits.

## Run it

```python
from langgraph.types import Command

config = {"configurable": {"thread_id": "review-1"}}
result = agent.invoke({"messages": [{"role": "user", "content":
    "In services-agreement.docx, raise the liability cap to twice the fees paid, make the term "
    "twenty-four months, and ask for a named deputy for the engagement lead. "
    "Save the result as services-agreement-reviewed.docx."}]}, config)

request = result["__interrupt__"][0].value
print(request["action_requests"][0]["description"])

if input("Approve? [y/N] ").strip().lower() == "y":
    decision = {"type": "approve"}
else:
    decision = {"type": "reject", "message": "The reviewer did not approve these changes."}

result = agent.invoke(Command(resume={"decisions": [decision]}), config)
print(result["messages"][-1].content)
```

The reviewer sees something like this; the exact edits depend on the model:

```text
Save 3 tracked change(s) to services-agreement-reviewed.docx?
- changeText: "capped at the fees paid" -> "capped at twice the fees paid"
- changeText: "continues for twelve months" -> "continues for twenty-four months"
- comment: "" -> "Ask for a named deputy as well."
Approve? [y/N] y
```

The reviewed file has the three changes as tracked changes and a comment by "Contract
assistant", next to the earlier review's changes and comments, which are kept.

If the model proposes text that is not in the document, the preview says so before anything
is saved:

```text
These edits would be refused:
Operation 0: no text matching "capped at the fee paid" is in the document. ...
```

## Going further

- Add a tool for [filling templates](word-templates.md) or
  [updating decks](powerpoint.md) the same way: queue the edits, show `preview()` to the
  reviewer, then save.
- For an agent host that speaks MCP, such as Claude Desktop or Copilot Studio, the
  [OfficeAgent MCP server](https://github.com/ilia-sokolov/OfficeAgent.NET) offers the full
  toolset on the same engine, and `langchain-mcp-adapters` can load it into LangChain.
