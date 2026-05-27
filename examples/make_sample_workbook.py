from __future__ import annotations

import zipfile
from pathlib import Path


def write(path: Path, files: dict[str, str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in files.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            archive.writestr(info, content)


files = {
    "[Content_Types].xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>""",
    "_rels/.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""",
    "xl/workbook.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
<sheet name="Inputs" sheetId="1" r:id="rId1"/>
<sheet name="Forecast" sheetId="2" r:id="rId2"/>
</sheets>
</workbook>""",
    "xl/_rels/workbook.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>""",
    "xl/worksheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:B6"/>
<sheetData>
<row r="1"><c r="A1" t="str"><v>Assumption</v></c><c r="B1" t="str"><v>Value</v></c></row>
<row r="2"><c r="A2" t="str"><v>Starting revenue</v></c><c r="B2"><v>125000</v></c></row>
<row r="3"><c r="A3" t="str"><v>Growth</v></c><c r="B3"><v>0.18</v></c></row>
<row r="4"><c r="A4" t="str"><v>Gross margin</v></c><c r="B4"><v>0.62</v></c></row>
<row r="5"><c r="A5" t="str"><v>Refresh date</v></c><c r="B5"><f>TODAY()</f><v>45123</v></c></row>
</sheetData>
</worksheet>""",
    "xl/worksheets/sheet2.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:E5"/>
<sheetData>
<row r="1"><c r="A1" t="str"><v>Metric</v></c><c r="B1"><v>2026</v></c><c r="C1"><v>2027</v></c><c r="D1"><v>2028</v></c><c r="E1"><v>Check</v></c></row>
<row r="2"><c r="A2" t="str"><v>Revenue</v></c><c r="B2"><f>Inputs!B2</f><v>125000</v></c><c r="C2"><f>B2*(1+Inputs!B3)</f><v>147500</v></c><c r="D2"><f>C2*(1+Inputs!B3)</f><v>174050</v></c></row>
<row r="3"><c r="A3" t="str"><v>Gross profit</v></c><c r="B3"><f>B2*Inputs!B4</f><v>77500</v></c><c r="C3"><f>C2*Inputs!B4</f><v>91450</v></c><c r="D3"><f>D2*Inputs!B4</f><v>107911</v></c></row>
<row r="4"><c r="A4" t="str"><v>External assumption</v></c><c r="B4"><f>'[old-budget.xlsx]Sheet1'!A1</f><v>1</v></c></row>
<row r="5"><c r="A5" t="str"><v>Error sample</v></c><c r="B5" t="e"><v>#DIV/0!</v></c></row>
</sheetData>
</worksheet>""",
}

write(Path(__file__).with_name("sample-model.xlsx"), files)
print("wrote examples/sample-model.xlsx")
