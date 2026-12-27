"""Makes made-up test files in the same layout as the Kanban workbook.

python make_dummy.py            -> dummy_kanban.xlsx, dated around today
"""
import sys
from datetime import date, timedelta

import xlsxwriter

MATS = [  # code, name, unit, per chair, stock, qc, lead, min days, moq, vendor
    ("3900000001", "Gas lift", "N", 1, 900, 0, 15, 6, 1000, "900001 VENDOR ALPHA"),
    ("3900000002", "Castor wheel", "N", 5, 30000, 500, 15, 8, 5000, "900001 VENDOR ALPHA"),
    ("3900000003", "Tilt mechanism", "N", 1, 2600, 0, 7, 5, 500, "900002 VENDOR BETA"),
    ("3900000004", "Nylon granule", "KG", 1.2, 9000, 0, 5, 4, 1000, "900003 VENDOR GAMMA"),
    ("3900000005", "Mesh fabric", "M", 0.8, 700, 100, 4, 3, 500, "900003 VENDOR GAMMA"),
    ("3900000006", "Carton box", "N", 1, 2000, 0, 3, 4, 1000, "900004 VENDOR DELTA"),
    ("3900000007", "Allen key", "N", 1, 1100, 0, 6, 5, 2000, "900004 VENDOR DELTA"),
    ("3900000008", "M8 washer", "N", 4, 80000, 0, 10, 5, 10000, ""),  # no vendor data, on purpose
]
SKUS = [("DUMMYCHAIRA", "1900000001", 5000), ("DUMMYCHAIRB", "1900000002", 3000),
        ("DUMMYCHAIRC", "1900000003", 500)]  # C has no BOM, on purpose


def month_end(y, m):
    return date(y + (m == 12), m % 12 + 1, 1) - timedelta(days=1)


def make(path, today):
    wb = xlsxwriter.Workbook(path)
    df = wb.add_format({"num_format": "dd-mm-yyyy"})

    def sheet(name, rows):
        ws = wb.add_worksheet(name)
        for r, row in enumerate(rows):
            for c, v in enumerate(row):
                if isinstance(v, date):
                    ws.write_datetime(r, c, v, df)
                elif v not in ("", None):
                    ws.write(r, c, v)

    inv_h = ["Material description", "Old Material", "Conversion Factor", "Material", "Base Unit of Measure",
             "Material type", "Model", "Material Group", "Plant", "Storage location", "Unrestricted",
             "Transit and Transfer", "Quality Inspection", "Stock in Transit", "Value Unrestricted", "Value in QualInsp."]
    inv = lambda loc, k: [[n, "", "", int(c), u, "ROH", "", "", "TEST", loc, round(s * k), 0,
                           q if loc == "RM01" else 0, 0, 0, 0] for c, n, u, _, s, q, *_ in MATS]
    sheet("Inventory Dump", [[""] * 15 + [7.7], inv_h, inv_h] + inv("RM01", 1))
    sheet("SF01 Inventory '"[:-2], [inv_h, inv_h] + inv("SF01", 0.1))

    po_h = ["Item", "Purchasing Document", "PO history/release documentation", "Purchasing Doc. Type", "Document Date",
            "Order Quantity", "Still to be delivered (qty)", "Supplier/Supplying Plant", "Purch. Doc. Category",
            "Purchasing Group", "Material", "Short Text", "Material Group", "Deletion indicator", "Item Category"]
    po = [[10, 8800000000 + i, "", "ZRPM", today - timedelta(days=20), m[8] * 4, f"{m[8] * 3:,}", m[9] or "900009 OTHER",
           "F", "P01", int(m[0]), m[1], "", "", ""] for i, m in enumerate(MATS)]
    po.append([10, 8800009999, "", "ZRPM", today, 5000, 5000, "900001 VENDOR ALPHA", "F", "P01", int(MATS[0][0]),
               MATS[0][1], "", "L", ""])  # deleted PO, must be ignored
    sheet("Open PO", [po_h + ["", "PO Pick", "", "Material"], po_h] + po)

    mv_h = ["Posting Date", "Plant", "Material", "Material Description", "Storage Location", "Movement Type",
            "Movement Type Text", "Base Unit of Measure", "Quantity", "Amt.in Loc.Cur.", "Cost Center", "Customer",
            "Purchase order", "Reference"]
    issue, grn = [], []
    for d in range(1, 41):
        dt = today - timedelta(days=d)
        if dt.weekday() == 6:
            continue
        for i, m in enumerate(MATS):
            q = round(320 * m[3])
            issue += [[dt.strftime("%d-%m-%Y"), "TEST", int(m[0]), m[1], loc, 311, "", m[2], sign * q, 0]
                      for loc, sign in (("SF01", 1), ("RM01", -1))]
            if d % 8 == i:
                grn.append([dt.strftime("%d-%m-%Y"), "TEST", int(m[0]), m[1], "RM01", 101, "GR goods receipt", m[2],
                            f"{m[8] * 2:,}", 0, "", "", 8800000000 + i, f"INV{d}{i}"])
    sheet("RM to SF-311", [mv_h] + issue)
    sheet("GRN-101", [mv_h, mv_h] + grn)

    m1 = month_end(today.year, today.month)
    m2 = month_end((m1 + timedelta(1)).year, (m1 + timedelta(1)).month)
    m3 = month_end((m2 + timedelta(1)).year, (m2 + timedelta(1)).month)
    last7 = [today - timedelta(days=i) for i in range(7)]
    fc = [["", "", "", "Monthly Projections"],
          ["CRM Code", "", "item_sku", m1, m2, m3, "Material Code", "Max (Current vs Projection)", m1, m2, m3,
           "BOM Check", "Current DRR"] + last7]
    for n, c, q in SKUS:
        fc.append(["", "", n, f"{q:,}", q * 1.1, q * 1.2, int(c), "", q / 25, "", "", "", q / 25]
                  + [0 if d.weekday() == 6 else round(q / 26) for d in last7])
    sheet("Forecast", fc)

    bom = [["Material", "Material Description", "Component", "Object description", "SUB Assembly", "Object description",
            "Base Unit of Measure", "Comp. Qty (BUn)", "", "Forecast Qty"]]
    for n, c, _ in SKUS[:2]:
        bom += [[int(c), n, int(m[0]), m[1], "", "", m[2], m[3]] for m in MATS]
    sheet("Box<>Comp", bom)

    vm = [["nu", "Vendor Name"], [""] * 29 + ["Item Code", "Item Name", "Vendor Code", "Vendor", "Manufacturing",
          "Transportation", "Total Lead time", "MOQ", "No of Vendors", "Used in SKUs", "LATEST BUY ON", "Prices",
          "Min Inventory old", "Min Inventory new"]]
    vm += [[""] * 29 + [int(m[0]), m[1], int(m[9][:6]), m[9], m[6] - 2, 2, m[6], m[8], "", "", "", "", 99, m[7]]
           for m in MATS if m[9]]
    sheet("VendorMaster1", vm)

    dr_h = ["", "Sr. No.", "Component", "Dispatching Vendor", "From PO", "Remarks", "Qunatity", "Coming On",
            "Dispatch Date", "Coming on"]
    dr = [[2, 1, int(MATS[0][0]), MATS[0][9], 8800000000, "", 3000, today + timedelta(days=4)],
          [2, 2, int(MATS[4][0]), MATS[4][9], 8800000004, "GRN pending", 1500, today - timedelta(days=1)],
          [2, 3, int(MATS[2][0]), "", "", "", "", ""]]
    sheet("Delivery_Raw", [["", "Projection DRR"], dr_h] + dr)
    wb.close()


if __name__ == "__main__":
    make(sys.argv[1] if len(sys.argv) > 1 else "dummy_kanban.xlsx", date.today())
