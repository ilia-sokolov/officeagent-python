# Update a PowerPoint deck from Python

[Update a native chart](recipes/powerpoint-chart.md) · [Inspect slide 3 before saving](https://ilia-sokolov.github.io/OfficeAgent.NET/visual-review/)

The quarter has closed. Your client expects the same deck with a new revenue series and a slide
of next steps. Update the chart and its embedded data, then save a separate copy.

[Q3 deck](samples/quarterly-review.pptx) · [Q4 deck](outputs/quarterly-review-q4.pptx) · [Chart recipe](recipes/powerpoint-chart.md)

| Before | After |
| --- | --- |
| ![Original chart for three quarters](images/q3.png) | ![Updated chart with Q4 revenue and target](images/q4.png) |

```bash
pip install officeagent
```

## Get the sample deck

A three-slide quarterly review with a title slide, a slide of commercial terms and a native
column chart.

```python
from urllib.request import urlretrieve

SAMPLES = "https://github.com/ilia-sokolov/officeagent-python/raw/main/docs/samples/"
urlretrieve(SAMPLES + "quarterly-review.pptx", "quarterly-review.pptx")
```

## See what is on each slide

```python
import officeagent

with officeagent.open("quarterly-review.pptx") as deck:
    print([slot["tag"] for slot in deck.slots])
    for node in deck.nodes:
        if node["kind"] in ("slide", "shape", "chart"):
            print(node["path"], "|", node["summary"])
```

```text
['slide256/Title 1', 'Subtitle 2', 'slide257/Title 1', 'Text Placeholder 2', 'slide258/Title 1']
slide#256 | slide 1: 2 text body/bodies
...
shape#256/2 | slide 1: placeholder 'Title 1' — "Q3 Client Review"
shape#256/3 | slide 1: placeholder 'Subtitle 2' — "Northwind Traders"
...
chart#258/3 | slide 3: OfficeAgent Chart 3
```

`slots` are the shapes you can fill by name. A name used on more than one slide, such as
`Title 1`, is qualified with its slide, as in `slide256/Title 1`. Rename shapes in PowerPoint's
Selection Pane to give your own deck fields like `ClientName`.

## Update the deck

```python
with officeagent.open("quarterly-review.pptx") as deck:
    # Named shapes
    deck.fill("slide256/Title 1", "Q4 Client Review")
    deck.fill("Subtitle 2", "Contoso Ltd")

    # Text anywhere on a slide
    deck.replace("Fixed fee: 58,000", "Fixed fee: 62,500")
    deck.replace("Go-live: 30 September", "Go-live: 15 January")

    # The data behind a native chart; its type, colours and layout stay
    chart = next(node for node in deck.nodes if node["kind"] == "chart")
    deck.set_chart_data(chart["path"], ["Q1", "Q2", "Q3", "Q4"], {
        "Revenue": [41.0, 44.5, 47.0, 52.5],
        "Target": [40.0, 45.0, 50.0, 52.0],
    })

    # A new slide on one of the deck's own layouts
    deck.add({"op": "insertSlide", "target": {"kind": "slide", "path": "slide#257"}, "position": "After",
              "slide": {"layout": "Title and Content", "title": "Next steps", "body": [
                  "Sign the change order by 19 December",
                  "Pilot users trained in the first week of January",
                  "Go-live on 15 January",
              ]}})

    # A comment for the reviewers
    deck.add({"op": "comment", "target": {"kind": "slide", "path": "slide#258"},
              "text": "Q4 revenue is provisional until the close on 9 January.", "author": "Finance"})

    report = deck.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    for change in report["changes"]:
        print(change["verb"], "|", change["before"], "->", change["after"])

    deck.save_as("quarterly-review-q4.pptx")
```

```text
fill | Q3 Client Review -> Q4 Client Review
fill | Northwind Traders -> Contoso Ltd
changeText | Fixed fee: 58,000 -> Fixed fee: 62,500
changeText | Go-live: 30 September -> Go-live: 15 January
setChartData | [chart: 2 series] -> [chart: 4 categories, 2 series: Revenue, Target]
insertSlide |  -> [Title and Content] Next steps, 3 bullet(s)
comment |  -> Q4 revenue is provisional until the close on 9 January.
```

All the edits are applied together. If one cannot be made, for example text that is not on any
slide, none is, and the error says which edit and why.

`set_chart_data` updates supported native charts and
the workbook embedded in the chart, so **Edit Data** in PowerPoint shows the new numbers.
Scatter, bubble, surface and stock charts are refused.

## Fill a deck for each client

The same steps in a loop give one deck per client, each checked before it is written:

```python
clients = {
    "Contoso Ltd": [41.0, 44.5, 47.0, 52.5],
    "Fabrikam Inc": [18.0, 19.5, 22.0, 23.5],
}

for client, revenue in clients.items():
    with officeagent.open("quarterly-review.pptx") as deck:
        deck.fill("Subtitle 2", client)
        chart = next(node for node in deck.nodes if node["kind"] == "chart")
        deck.set_chart_data(chart["path"], ["Q1", "Q2", "Q3", "Q4"], {"Revenue": revenue})
        report = deck.preview()
        if not report["isValid"]:
            raise ValueError(report["errors"])
        deck.save_as(f"review-{client.split()[0].lower()}.pptx")
```

## Good to know

- Decks have no tracked changes in PowerPoint, so edits are always made directly. Save to a new
  file with `save_as` to keep the original.
- Tables: `fill_table` replaces the rows of an existing table, keeping each cell's formatting.
  Table paths come from `deck.tables`.
- The [PowerPoint reference](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/powerpoint.md)
  lists every slide, shape, image, table and chart operation `deck.add` accepts.

## Next

- [Update an Excel workbook](excel.md) without losing its formulas and formatting.
- [Fill a Word template](word-templates.md) for one customer or a batch.
