import csv

with open('rejection_file_3.csv', 'r') as f:
    r = list(csv.reader(f))
    headers = [c.strip() for c in r[0]]
    records = []
    for row in r[1:]:
        if not row or not any(row) or "TOTAL" in "".join(row) or not row[0].strip(): continue
        rec = {}
        for idx, h in enumerate(headers):
            val = row[idx].strip() if idx < len(row) else ""
            if val.isdigit(): val = int(val)
            rec[h] = val
        records.append(rec)

print("Headers:", headers)
print("Records count:", len(records))

# Test X = Operator, Y = Rejected Qty, Aggregation = SUM
from collections import defaultdict
op_rejections = defaultdict(int)
for r in records:
    op = r.get('Operator', '')
    qty = r.get('Rejected Qty', 0)
    if isinstance(qty, (int, float)):
        op_rejections[op] += qty

print("\nOperator vs Rejected Qty (SUM):")
for op, total in sorted(op_rejections.items(), key=lambda x: x[1], reverse=True):
    print(f"  {op}: {total}")
