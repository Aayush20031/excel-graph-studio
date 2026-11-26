import zipfile

def create_project_management_xlsx(filename):
    content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>'''

    rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''

    workbook_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Project Tasks" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>'''

    workbook_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>'''

    # Replicate the user's exact spreadsheet structure:
    # Row 1: empty
    # Row 2: B2 = "Excel Sample Data"
    # Row 3: empty
    # Row 4: B4 = "Project Management Data"
    # Row 5: empty
    # Row 6: B6 = Project Name, C6 = Task Name, D6 = Assigned to, E6 = Start Date, F6 = Days Required, G6 = End Date, H6 = Progress
    # Row 7+: Data rows
    
    tasks = [
        ("Marketing", "Market Research", "Alice", "2024-01-01", 13, "2024-01-14", 0.78),
        ("Marketing", "Content Creation", "Bob", "2024-01-14", 14, "2024-01-28", 1.0),
        ("Marketing", "Social Media Planning", "Charlie", "2024-01-28", 22, "2024-02-19", 0.45),
        ("Marketing", "Campaign Analysis", "Daisy", "2024-02-18", 25, "2024-03-14", 0.0),
        ("Product Dev", "Prototype Development", "Ethan", "2024-01-02", 18, "2024-01-20", 1.0),
        ("Product Dev", "Quality Assurance", "Fiona", "2024-01-20", 10, "2024-01-30", 0.78),
        ("Product Dev", "User Interface Design", "Gabriel", "2024-02-04", 25, "2024-02-29", 0.0),
        ("Customer Svc", "Service Improvement", "Hannah", "2024-02-01", 22, "2024-02-23", 1.0),
        ("Customer Svc", "Ticket Resolution", "Ian", "2024-02-24", 25, "2024-03-20", 1.0),
        ("Customer Svc", "Customer Feedback", "Julia", "2024-03-21", 30, "2024-04-20", 0.0),
        ("Financial", "Budget Analysis", "Kevin", "2024-02-02", 22, "2024-02-24", 0.1),
        ("Financial", "Financial Reporting", "Mark", "2024-02-13", 21, "2024-02-09", 0.78),
        ("Financial", "Investment Planning", "Mark", "2024-03-19", 25, "2024-04-13", 1.0),
        ("Research", "Market Trends Analysis", "Nathan", "2024-01-02", 23, "2024-01-25", 0.5),
        ("Research", "Data Collection", "Olivia", "2024-01-26", 32, "2024-02-27", 0.0),
        ("Research", "Research Paper Writing", "Peter", "2024-02-28", 27, "2024-03-26", 0.0),
        ("Development", "Software Development", "Quinn", "2024-01-02", 36, "2024-02-07", 1.0),
        ("Development", "Feature Enhancement", "Rachel", "2024-02-08", 34, "2024-03-13", 0.0),
        ("Development", "Code Review", "Sam", "2024-03-14", 30, "2024-04-13", 0.0),
        ("Production", "Manufacturing", "Tim", "2024-01-03", 47, "2024-02-19", 0.3),
        ("Production", "Quality Control", "Ursula", "2024-02-17", 27, "2024-03-15", 0.0),
        ("Production", "Packaging Design", "Victor", "2024-03-14", 22, "2024-04-05", 0.0),
        ("Sales", "Lead Generation", "Wendy", "2024-01-03", 60, "2024-03-03", 0.7),
        ("Sales", "Client Meetings", "Xavier", "2024-01-06", 20, "2024-01-26", 0.78),
        ("Sales", "Contract Negotiation", "Yvette", "2024-02-03", 35, "2024-03-09", 0.0),
        ("Support", "Technical Support", "Zoe", "2024-01-01", 25, "2024-01-26", 1.0),
        ("Support", "Bug Fixes", "Aaron", "2024-01-27", 31, "2024-02-27", 1.0),
        ("Support", "Software Updates", "Bella", "2024-03-02", 22, "2024-03-24", 0.0),
        ("Operations", "Process Optimization", "Calvin", "2024-01-03", 30, "2024-02-02", 0.4),
        ("Operations", "Inventory Management", "Diane", "2024-02-03", 25, "2024-02-28", 0.0),
        ("Operations", "Facility Maintenance", "Edward", "2024-02-29", 20, "2024-03-20", 0.0),
        ("Consulting", "Strategic Planning", "Fiona", "2024-01-02", 35, "2024-02-06", 0.6),
        ("Consulting", "Market Expansion", "Gary", "2024-02-02", 32, "2024-03-05", 0.0),
        ("Consulting", "Client Advisory", "Helen", "2024-03-06", 25, "2024-03-31", 0.0),
        ("Training", "Employee Training", "Isaac", "2024-01-04", 27, "2024-01-31", 0.8),
        ("Training", "Certification Programs", "Jane", "2024-01-28", 30, "2024-02-27", 0.0),
        ("Training", "Skill Development", "Kyle", "2024-02-28", 22, "2024-03-21", 0.0),
        ("Events", "Event Planning", "Laura", "2024-01-03", 25, "2024-01-28", 0.3),
        ("Events", "Conference Management", "Mike", "2024-02-03", 20, "2024-02-23", 0.0),
        ("Events", "Sponsorship Coordination", "Nancy", "2024-02-24", 35, "2024-03-30", 0.0),
        ("Logistics", "Supply Chain Management", "Oscar", "2024-01-03", 25, "2024-01-28", 0.5),
        ("Logistics", "Transportation Planning", "Patricia", "2024-01-29", 30, "2024-02-28", 1.0),
        ("Logistics", "Inventory Optimization", "Quentin", "2024-03-29", 20, "2024-04-18", 0.0),
        ("Engineering", "Product Design", "Rachel", "2024-01-02", 25, "2024-01-27", 0.2),
        ("Engineering", "System Integration", "Sam", "2024-02-02", 22, "2024-02-24", 0.0),
        ("Engineering", "Prototype Testing", "Tom", "2024-02-23", 27, "2024-03-21", 0.0)
    ]

    rows_xml = []
    # Row 2 title
    rows_xml.append('<row r="2"><c r="B2" t="inlineStr"><is><t>Excel Sample Data</t></is></c></row>')
    # Row 4 subtitle
    rows_xml.append('<row r="4"><c r="B4" t="inlineStr"><is><t>Project Management Data</t></is></c></row>')
    # Row 6 headers: B=Project Name, C=Task Name, D=Assigned to, E=Start Date, F=Days Required, G=End Date, H=Progress
    rows_xml.append('''<row r="6">
      <c r="B6" t="inlineStr"><is><t>Project Name</t></is></c>
      <c r="C6" t="inlineStr"><is><t>Task Name</t></is></c>
      <c r="D6" t="inlineStr"><is><t>Assigned to</t></is></c>
      <c r="E6" t="inlineStr"><is><t>Start Date</t></is></c>
      <c r="F6" t="inlineStr"><is><t>Days Required</t></is></c>
      <c r="G6" t="inlineStr"><is><t>End Date</t></is></c>
      <c r="H6" t="inlineStr"><is><t>Progress</t></is></c>
    </row>''')

    for idx, (p_name, t_name, assigned, s_date, days, e_date, prog) in enumerate(tasks, start=7):
        rows_xml.append(f'''<row r="{idx}">
          <c r="B{idx}" t="inlineStr"><is><t>{p_name}</t></is></c>
          <c r="C{idx}" t="inlineStr"><is><t>{t_name}</t></is></c>
          <c r="D{idx}" t="inlineStr"><is><t>{assigned}</t></is></c>
          <c r="E{idx}" t="inlineStr"><is><t>{s_date}</t></is></c>
          <c r="F{idx}"><v>{days}</v></c>
          <c r="G{idx}" t="inlineStr"><is><t>{e_date}</t></is></c>
          <c r="H{idx}"><v>{prog}</v></c>
        </row>''')

    sheet1_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    {''.join(rows_xml)}
  </sheetData>
</worksheet>'''

    with zipfile.ZipFile(filename, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', content_types)
        z.writestr('_rels/.rels', rels)
        z.writestr('xl/workbook.xml', workbook_xml)
        z.writestr('xl/_rels/workbook.xml.rels', workbook_rels)
        z.writestr('xl/worksheets/sheet1.xml', sheet1_xml)

    print(f"Created {filename}")

if __name__ == "__main__":
    create_project_management_xlsx(r"C:\Users\Aayush\.gemini\antigravity\scratch\excel-visualizer\Project_Management_Sample_Data.xlsx")
