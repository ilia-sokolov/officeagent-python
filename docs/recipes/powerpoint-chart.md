# Update a PowerPoint chart and its embedded Excel data in Python

Add Q4 values to the revenue chart while keeping the slide and chart type.

Install with `python -m pip install officeagent`. Download into an empty working directory [quarterly-review.pptx](../samples/quarterly-review.pptx).

```python
import officeagent

with officeagent.open("quarterly-review.pptx") as deck:
    charts = [n for n in deck.nodes if n["kind"] == "chart"]
    chart, = charts  # the sample has exactly one chart
    deck.set_chart_data(chart["path"], ["Q1", "Q2", "Q3", "Q4"], {
        "Revenue": [41, 44.5, 47, 52.5], "Target": [40, 45, 50, 52],
    })
    report = deck.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(report["changes"])
    deck.save_as("updated.pptx")
```

## Inspect slide 3 before saving

[Run the MCP rendering example](https://ilia-sokolov.github.io/OfficeAgent.NET/visual-review/) on the original sample. It uses the same series and returns page images for the original and proposed slide. Check the Q4 labels, chart bounds and legend. Python `preview()` validates the plan without drawing slides. For a registered deck, [keep the edit on its connection](https://ilia-sokolov.github.io/OfficeAgent.NET/managed-edit/).

## Check the result

Open the [updated deck](../outputs/updated.pptx) and check Q4 via Edit Data. On a larger deck, select a chart by its inspected path. Scatter, bubble, surface and stock charts are unsupported. [Update the entire presentation](../powerpoint.md).
