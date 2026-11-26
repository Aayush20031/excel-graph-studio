import zipfile
import os

def create_simple_xlsx(filename):
    content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>'''

    rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''

    workbook_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sales &amp; Revenue" sheetId="1" r:id="rId1"/>
    <sheet name="Marketing &amp; Growth" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>'''

    workbook_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>'''

    # Sheet 1: Sales Data
    # Headers: Category, Region, Revenue, Profit, Units
    sheet1_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Category</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Region</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Revenue</t></is></c>
      <c r="D1" t="inlineStr"><is><t>Profit</t></is></c>
      <c r="E1" t="inlineStr"><is><t>Units</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>Laptops</t></is></c>
      <c r="B2" t="inlineStr"><is><t>North America</t></is></c>
      <c r="C2"><v>154000</v></c>
      <c r="D2"><v>46200</v></c>
      <c r="E2"><v>120</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Smartphones</t></is></c>
      <c r="B3" t="inlineStr"><is><t>Europe</t></is></c>
      <c r="C3"><v>189000</v></c>
      <c r="D3"><v>56700</v></c>
      <c r="E3"><v>240</v></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>Monitors</t></is></c>
      <c r="B4" t="inlineStr"><is><t>Asia Pacific</t></is></c>
      <c r="C4"><v>78000</v></c>
      <c r="D4"><v>23400</v></c>
      <c r="E4"><v>195</v></c>
    </row>
    <row r="5">
      <c r="A5" t="inlineStr"><is><t>Accessories</t></is></c>
      <c r="B5" t="inlineStr"><is><t>North America</t></is></c>
      <c r="C5"><v>45000</v></c>
      <c r="D5"><v>18000</v></c>
      <c r="E5"><v>650</v></c>
    </row>
    <row r="6">
      <c r="A6" t="inlineStr"><is><t>Tablets</t></is></c>
      <c r="B6" t="inlineStr"><is><t>Europe</t></is></c>
      <c r="C6"><v>98000</v></c>
      <c r="D6"><v>29400</v></c>
      <c r="E6"><v>140</v></c>
    </row>
    <row r="7">
      <c r="A7" t="inlineStr"><is><t>Laptops</t></is></c>
      <c r="B7" t="inlineStr"><is><t>Asia Pacific</t></is></c>
      <c r="C7"><v>210000</v></c>
      <c r="D7"><v>63000</v></c>
      <c r="E7"><v>175</v></c>
    </row>
  </sheetData>
</worksheet>'''

    # Sheet 2: Marketing & Growth
    sheet2_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Channel</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Ad Spend</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Conversions</t></is></c>
      <c r="D1" t="inlineStr"><is><t>CAC</t></is></c>
      <c r="E1" t="inlineStr"><is><t>ROAS</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>Google Ads</t></is></c>
      <c r="B2"><v>45000</v></c>
      <c r="C2"><v>1250</v></c>
      <c r="D2"><v>36</v></c>
      <c r="E2"><v>4.2</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Meta Social</t></is></c>
      <c r="B3"><v>32000</v></c>
      <c r="C3"><v>980</v></c>
      <c r="D3"><v>32.6</v></c>
      <c r="E3"><v>3.8</v></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>LinkedIn B2B</t></is></c>
      <c r="B4"><v>28000</v></c>
      <c r="C4"><v>420</v></c>
      <c r="D4"><v>66.7</v></c>
      <c r="E4"><v>5.4</v></c>
    </row>
    <row r="5">
      <c r="A5" t="inlineStr"><is><t>Organic &amp; SEO</t></is></c>
      <c r="B5"><v>12000</v></c>
      <c r="C5"><v>2100</v></c>
      <c r="D5"><v>5.7</v></c>
      <c r="E5"><v>9.2</v></c>
    </row>
  </sheetData>
</worksheet>'''

    with zipfile.ZipFile(filename, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', content_types)
        z.writestr('_rels/.rels', rels)
        z.writestr('xl/workbook.xml', workbook_xml)
        z.writestr('xl/_rels/workbook.xml.rels', workbook_rels)
        z.writestr('xl/worksheets/sheet1.xml', sheet1_xml)
        z.writestr('xl/worksheets/sheet2.xml', sheet2_xml)
    print(f"Created {filename}")

if __name__ == "__main__":
    create_simple_xlsx(r"C:\Users\Aayush\.gemini\antigravity\scratch\excel-visualizer\Sample_MultiSheet_Workbook.xlsx")
