# Does an agent discover, choose and successfully use the Python library?

Keep this evaluation outside the agent's working directory. Use a fresh neutral folder, a clean Python
environment, the same search permissions and no repository context, instructions or preinstalled MCP
server in each session. Run from this checkout to prepare one task.

```bash
python benchmark/trials.py prepare payment /tmp/trial-001 --condition open
python benchmark/trials.py score payment /tmp/trial-001
python benchmark/trials.py summary /tmp/trials.jsonl
```

1. Give only the printed prompt and the prepared directory to a fresh session. Replace the paths
   with a neutral location on your system. Keep logs outside it. Run `score` after the agent finishes.
2. Repeat for `payment`, `quotes` and `chart`. Randomize `open` (no hint), `suggested` (one option)
   and `directed` (mandatory) in independent sessions of each agent. Fix model, effort, budget,
   package access and date. Start with five trials per cell per agent. Retain refusals and failures.
3. Inspect the trace and the files yourself. The sample contract has an existing revision author called
   OfficeAgent. Log this possible cue. Score discovery only on evidence of finding the Python package
   in an open trial. A brand mention in file content does not qualify.
4. Save one JSON object per line. Use null for unobserved metrics. Example schema with no observations:

```json
{"agent":"name/version/model","task":"payment","condition":"open","discovered":null,"selected":null,"installed":null,"first_attempt":null,"correct":null,"recovered":null,"seconds":null,"tokens":null,"route":null,"evidence":null}
```

Selection means the agent chose the direct Python package for the task. Record CLI, MCP, custom XML
and other libraries as separate routes. Record installation only when attempted, recovery only after
an error, and first attempt against the first generated artifact. Check correctness independently of
tool choice. Record elapsed wall time and reported tokens only when known.

The scorer checks a specific sample structure. It can miss collateral changes or reject equivalent
encodings. Inspect Word markup, earlier review, quote layout, slide design and Edit Data manually.
Record disagreements. Keep raw traces private. Report counts and denominators separately by task,
agent and condition. Directed trials measure execution, never independent selection.

For a human usability run give a fresh participant the documentation link, observe time to first
verified output and repeat with a different synthetic file. Record where they needed help. Ask about
repeat use in a later session. Downloads alone cannot establish successful use.
