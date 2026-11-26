import csv, re

def parse_and_clean_rejection_csv(filepath):
    with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
        lines = [line.rstrip('\r\n') for line in f]

    # Parse raw rows
    raw_rows = []
    for line in lines:
        if not line.strip():
            continue
        # Use csv reader on single line
        row = next(csv.reader([line]))
        raw_rows.append(row)

    # 1. Detect Header Row
    best_idx = 0
    best_score = -1
    for r in range(min(len(raw_rows), 15)):
        row = raw_rows[r]
        # Count non-empty strings
        non_empty = [c.strip() for c in row if c.strip()]
        if len(non_empty) < 2:
            continue
        text_count = sum(1 for c in non_empty if not c.replace('.', '', 1).isdigit())
        score = text_count * 2 + len(non_empty)
        if score > best_score:
            best_score = score
            best_idx = r

    header_row = raw_rows[best_idx]
    # Trim trailing empty header columns
    last_col_idx = 0
    for idx, c in enumerate(header_row):
        if c.strip():
            last_col_idx = idx

    headers = [c.strip() for c in header_row[:last_col_idx + 1]]
    print(f"File: {filepath.split('/')[-1]}")
    print(f"  Header at row {best_idx + 1}: {headers}")

    # Process data rows
    clean_records = []
    last_date = ""

    for r in range(best_idx + 1, len(raw_rows)):
        row = raw_rows[r]
        row_slice = row[:last_col_idx + 1]
        
        # Check if summary / footer row
        first_few = " ".join([str(c).upper() for c in row_slice[:4]])
        if any(term in first_few for term in ["TOTAL", "PREPARED BY", "APPROVED BY", "INHOUSE REJECT"]):
            continue
        if not any(c.strip() for c in row_slice):
            continue

        rec = {}
        for idx, h in enumerate(headers):
            val = row_slice[idx].strip() if idx < len(row_slice) else ""
            rec[h] = val

        # Forward fill date if date column exists and is empty
        date_col = next((h for h in headers if "DATE" in h.upper()), None)
        if date_col:
            if rec[date_col]:
                last_date = rec[date_col]
            else:
                rec[date_col] = last_date

        clean_records.append(rec)

    print(f"  Clean records extracted: {len(clean_records)}")
    if clean_records:
        print(f"  Sample row 1: {clean_records[0]}")
    print("-" * 50)

for i in [1, 2, 3, 4]:
    parse_and_clean_rejection_csv(f"C:/Users/Aayush/.gemini/antigravity/scratch/excel-visualizer/rejection_file_{i}.csv")
