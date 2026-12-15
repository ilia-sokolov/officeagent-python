from urllib.request import urlopen
import officeagent

url = "https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/samples/services-agreement.docx"
with urlopen(url, timeout=30) as response:
    contract = response.read()

with officeagent.open(contract, name="contract.docx", track_changes=True, author="Legal review") as doc:
    doc.replace("thirty days", "forty-five days")
    doc.comment("each undisputed invoice", "Can we agree on 45 days?", author="Legal review")
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    for change in report["changes"]:
        print(change["verb"], change["context"], "->", change["after"])
    doc.save_as("reviewed.docx")
