import csv, json

def build_unified_dataset():
    f1_records = []
    with open('rejection_file_1.csv', 'r') as f:
        r = list(csv.reader(f))
        last_d = ""
        for row in r[1:]:
            if not row or not any(row) or "TOTAL" in "".join(row): continue
            d = row[0].strip() or last_d
            last_d = d
            f1_records.append({
                "Date": d,
                "Department": "Threading",
                "Machine": row[1].strip(),
                "Part Name": row[2].strip(),
                "Operator": row[3].strip() or "Unassigned",
                "Reject Qty": int(row[4].strip()) if row[4].strip().isdigit() else 0,
                "Defect Reason": row[5].strip()
            })

    f2_records = []
    with open('rejection_file_2.csv', 'r') as f:
        r = list(csv.reader(f))
        for row in r[2:]:
            if not row or not any(row[:6]) or "TOTAL" in "".join(row[:6]): continue
            f2_records.append({
                "Date": row[0].strip(),
                "Department": "Machining",
                "Part Name": row[1].strip(),
                "Operator": row[2].strip() or "Unassigned",
                "Machine": row[3].strip(),
                "Reject Qty": int(row[4].strip()) if row[4].strip().isdigit() else 0,
                "Defect Reason": row[5].strip()
            })

    f3_records = []
    with open('rejection_file_3.csv', 'r') as f:
        r = list(csv.reader(f))
        for row in r[1:]:
            if not row or not any(row[:7]) or "TOTAL" in "".join(row[:7]) or not row[0].strip(): continue
            qty = row[5].strip()
            if not qty.isdigit(): continue
            f3_records.append({
                "Date": row[0].strip(),
                "Department": "Forging",
                "Machine": f"{row[1].strip()} ({row[2].strip()})",
                "Operator": row[3].strip() or "Unassigned",
                "Part Name": row[4].strip(),
                "Reject Qty": int(qty),
                "Defect Reason": row[6].strip()
            })

    f4_records_raw = []
    f4_records_unpivoted = []
    with open('rejection_file_4.csv', 'r') as f:
        r = list(csv.reader(f))
        headers = [c.strip() for c in r[3]]
        for row in r[4:]:
            if not row or not any(row) or "TOTAL" in "".join(row) or "PREPARED" in "".join(row) or "INHOUSE" in "".join(row): continue
            d_raw = row[0].strip()
            if not d_raw: continue
            parts = d_raw.split('.')
            d_std = f"{parts[2]}-{parts[1]}-{parts[0]}" if len(parts) == 3 else d_raw

            inspector = row[1].strip()
            part_name = row[2].strip()
            qty_check = int(row[3].strip()) if row[3].strip().isdigit() else 0

            raw_item = {
                "Date": d_std,
                "Inspector": inspector,
                "Part Name": part_name,
                "Qty Checked": qty_check
            }
            for d_idx, def_name in enumerate(headers[4:13], start=4):
                val = row[d_idx].strip() if d_idx < len(row) else ""
                val_int = int(val) if val.isdigit() else 0
                raw_item[def_name] = val_int
                if val_int > 0:
                    f4_records_unpivoted.append({
                        "Date": d_std,
                        "Department": "Final Inspection",
                        "Machine": "Inspection Bench",
                        "Operator": inspector,
                        "Part Name": part_name,
                        "Reject Qty": val_int,
                        "Defect Reason": def_name
                    })
            f4_records_raw.append(raw_item)

    combined = f1_records + f2_records + f3_records + f4_records_unpivoted

    data_bundle = {
        'rejection_threading': {
            'name': '1. Threading Inprocess Rejection',
            'description': 'File 1: Forward-filled dates, stripped totals. (Date, Machine, Part, Operator, Reject Qty, Reason)',
            'data': f1_records
        },
        'rejection_machining': {
            'name': '2. Machining Inprocess Rejection',
            'description': 'File 2: Auto-trimmed 1000+ ghost columns & titles. (Date, Part, Operator, Machine, Reject Qty, Reason)',
            'data': f2_records
        },
        'rejection_forging': {
            'name': '3. Forging Rejection Log',
            'description': 'File 3: Cleaned remarks & machine codes. (Date, Machine, Operator, Part Name, Reject Qty, Defect Reason)',
            'data': f3_records
        },
        'rejection_inspection_matrix': {
            'name': '4. Final Inspection (Defect Matrix)',
            'description': 'File 4: Wide matrix format with 9 individual defect columns (Drilling, Grooving, Crack, Forging, Burr, etc.)',
            'data': f4_records_raw
        },
        'rejection_unified_all': {
            'name': '🌟 Consolidated Rejection Log (All 4 Departments)',
            'description': 'All 4 files standardized, cleaned, unpivoted, and merged into 436 defect records across Threading, Machining, Forging, and Inspection.',
            'data': combined
        }
    }

    with open('rejection_datasets.json', 'w') as f:
        json.dump(data_bundle, f, indent=2)

    print('Saved rejection_datasets.json successfully!')

build_unified_dataset()
