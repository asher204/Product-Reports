import base64
import io
import json
from flask import Flask, request, jsonify
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

app = Flask(__name__)

DARK_BG   = "1A1A2E"
MID_BG    = "16213E"
ACCENT    = "0F3460"
GRO_COL   = "185FA5"
SERA_COL  = "0F6E56"
SPF_COL   = "993C1D"
HEADER_FG = "FFFFFF"
BODY_FG   = "1A1A2E"
MUTED     = "5F5E5A"
ROW_ALT   = "F4F6FB"
ROW_WHITE = "FFFFFF"
BORDER_C  = "D3D1C7"
NEG_BG    = "FCEBEB"
POS_BG    = "EAF3DE"
NEU_BG    = "FAEEDA"
FATHOM_BG = "EEEDFE"
EMAIL_BG  = "FAEEDA"

PROD_COLOR_MAP = {"GRO": GRO_COL, "SERA": SERA_COL, "SPF": SPF_COL}
SENTIMENT_FILL = {"Positive": POS_BG, "Negative": NEG_BG, "Neutral": NEU_BG}

def bd(color=BORDER_C):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def bdb(color=BORDER_C):
    return Border(bottom=Side(style="thin", color=color))

def hf(color): return PatternFill("solid", fgColor=color)
def cf(color): return PatternFill("solid", fgColor=color)


def build_workbook(data):
    week_start  = data.get("weekStart", "")
    week_end    = data.get("weekEnd", "")
    pipelines   = data.get("pipelines", [])
    total_deals = data.get("totalDeals", 0)
    products    = data.get("products", {})

    week_label     = f"{week_start} - {week_end}"
    pipeline_label = " · ".join(pipelines)

    all_feedback = []
    for prod, deals in products.items():
        for deal in deals:
            for fb in deal.get("feedback", []):
                all_feedback.append({
                    "product":   prod,
                    "dealName":  deal.get("dealName", ""),
                    "pipeline":  deal.get("pipeline", ""),
                    "source":    fb.get("source", "").capitalize(),
                    "category":  fb.get("category", "").capitalize(),
                    "sentiment": fb.get("sentiment", "").capitalize(),
                    "text":      fb.get("text", ""),
                    "fathomUrl": fb.get("fathomUrl"),
                    "hsUrl":     deal.get("hubspotUrl", ""),
                })

    deals_with_fb = sum(1 for prod, deals in products.items() for deal in deals if deal.get("feedback"))
    total_items = len(all_feedback)
    from_fathom = sum(1 for f in all_feedback if f["source"].lower() == "fathom")
    from_email  = sum(1 for f in all_feedback if f["source"].lower() == "email")

    prod_stats = {}
    for prod in ["GRO", "SERA", "SPF"]:
        items = [f for f in all_feedback if f["product"] == prod]
        prod_stats[prod] = {
            "deals":     sum(1 for d in products.get(prod, []) if d.get("feedback")),
            "total":     len(items),
            "bugs":      sum(1 for f in items if f["category"].lower() == "bug"),
            "features":  sum(1 for f in items if f["category"].lower() == "feature"),
            "usability": sum(1 for f in items if f["category"].lower() == "usability"),
            "positive":  sum(1 for f in items if f["sentiment"].lower() == "positive"),
        }

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    for col, w in {"B":28,"C":22,"D":14,"E":14,"F":14,"G":14,"H":14}.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells("B1:H1")
    ws["B1"].value = "SENSE EDUCATION  -  WEEKLY PRODUCT FEEDBACK REPORT"
    ws["B1"].font = Font(name="Arial", size=14, bold=True, color=HEADER_FG)
    ws["B1"].fill = hf(DARK_BG)
    ws["B1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 36

    ws.merge_cells("B2:H2")
    ws["B2"].value = f"Week of {week_label}  |  Pipelines: {pipeline_label}"
    ws["B2"].font = Font(name="Arial", size=10, color=HEADER_FG)
    ws["B2"].fill = hf(ACCENT)
    ws["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 10

    kpi_labels = ["Deals Reviewed","Deals with Feedback","Total Items","From Fathom","From Email","GRO Items","SERA Items"]
    kpi_values = [total_deals, deals_with_fb, total_items, from_fathom, from_email,
                  prod_stats["GRO"]["total"], prod_stats["SERA"]["total"]]

    for col, lbl in zip(["B","C","D","E","F","G","H"], kpi_labels):
        c = ws[f"{col}4"]
        c.value = lbl
        c.font = Font(name="Arial", size=9, bold=True, color=MUTED)
        c.fill = cf(ROW_ALT)
        c.alignment = Alignment(horizontal="center", vertical="bottom", wrap_text=True)
    ws.row_dimensions[4].height = 28

    for col, val in zip(["B","C","D","E","F","G","H"], kpi_values):
        c = ws[f"{col}5"]
        c.value = val
        c.font = Font(name="Arial", size=22, bold=True, color=BODY_FG)
        c.fill = cf(ROW_ALT)
        c.alignment = Alignment(horizontal="center", vertical="top")
        c.border = bdb()
    ws.row_dimensions[5].height = 32
    ws.row_dimensions[6].height = 8

    ws.merge_cells("B7:H7")
    ws["B7"].value = "Feedback by Product"
    ws["B7"].font = Font(name="Arial", size=10, bold=True, color=HEADER_FG)
    ws["B7"].fill = hf(MID_BG)
    ws["B7"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[7].height = 20

    for col, lbl in zip(["B","C","D","E","F","G","H"],
                        ["Product","Deals with Feedback","Total Items","Bugs","Feature Requests","Usability Issues","Positive Signals"]):
        c = ws[f"{col}8"]
        c.value = lbl
        c.font = Font(name="Arial", size=9, bold=True, color=HEADER_FG)
        c.fill = hf(ACCENT)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd()
    ws.row_dimensions[8].height = 18

    for i, prod in enumerate(["GRO", "SERA", "SPF"]):
        row = 9 + i
        ws.row_dimensions[row].height = 20
        bg = ROW_WHITE if i % 2 == 0 else ROW_ALT
        s = prod_stats[prod]
        color = PROD_COLOR_MAP.get(prod, ACCENT)
        for col, val in zip(["B","C","D","E","F","G","H"],
                            [prod, s["deals"], s["total"], s["bugs"], s["features"], s["usability"], s["positive"]]):
            c = ws[f"{col}{row}"]
            c.value = val
            c.border = bd()
            if col == "B":
                c.font = Font(name="Arial", size=10, bold=True, color=HEADER_FG)
                c.fill = hf(color)
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.font = Font(name="Arial", size=10, color=BODY_FG)
                c.fill = cf(bg)
                c.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[12].height = 8
    ws.merge_cells("B13:H13")
    ws["B13"].value = data.get("summaryNote", "")
    ws["B13"].font = Font(name="Arial", size=9, italic=True, color=MUTED)
    ws["B13"].fill = cf(ROW_ALT)
    ws["B13"].alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    ws.row_dimensions[13].height = 40

    ws2 = wb.create_sheet("All Feedback")
    ws2.sheet_view.showGridLines = False
    ws2.column_dimensions["A"].width = 3
    for col, w in {"B":22,"C":28,"D":20,"E":14,"F":14,"G":14,"H":60,"I":16,"J":36}.items():
        ws2.column_dimensions[col].width = w

    ws2.merge_cells("B1:J1")
    ws2["B1"].value = f"ALL FEEDBACK ITEMS  -  {week_label}"
    ws2["B1"].font = Font(name="Arial", size=13, bold=True, color=HEADER_FG)
    ws2["B1"].fill = hf(DARK_BG)
    ws2["B1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws2.row_dimensions[1].height = 32
    ws2.row_dimensions[2].height = 6

    for col, head in zip(["B","C","D","E","F","G","H","I","J"],
                         ["Product","Deal Name","Pipeline","Source","Category","Sentiment","Feedback","Fathom Link","HubSpot URL"]):
        c = ws2[f"{col}3"]
        c.value = head
        c.font = Font(name="Arial", size=9, bold=True, color=HEADER_FG)
        c.fill = hf(ACCENT)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = bd()
    ws2.row_dimensions[3].height = 20

    if not all_feedback:
        ws2.merge_cells("B4:J4")
        ws2["B4"].value = "No product feedback found this week."
        ws2["B4"].font = Font(name="Arial", size=10, italic=True, color=MUTED)
        ws2["B4"].fill = cf(ROW_ALT)
        ws2["B4"].alignment = Alignment(horizontal="center", vertical="center")
        ws2.row_dimensions[4].height = 28
    else:
        for i, fb in enumerate(all_feedback):
            row = 4 + i
            ws2.row_dimensions[row].height = 52
            bg = ROW_WHITE if i % 2 == 0 else ROW_ALT
            src = fb["source"]
            furl = fb.get("fathomUrl")
            hsurl = fb.get("hsUrl", "")
            for col, val in zip(["B","C","D","E","F","G","H","I","J"],
                                [fb["product"], fb["dealName"], fb["pipeline"], src,
                                 fb["category"], fb["sentiment"], fb["text"], furl, hsurl]):
                c = ws2[f"{col}{row}"]
                c.border = bd()
                if col == "B":
                    c.value = val; c.font = Font(name="Arial", size=9, bold=True, color=HEADER_FG)
                    c.fill = hf(PROD_COLOR_MAP.get(val, ACCENT))
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif col == "E":
                    c.value = val; c.fill = cf(FATHOM_BG if src.lower() == "fathom" else EMAIL_BG)
                    c.font = Font(name="Arial", size=9, color=BODY_FG)
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif col == "F":
                    c.value = val; c.fill = cf(SENTIMENT_FILL.get(val, ROW_ALT))
                    c.font = Font(name="Arial", size=9, bold=True, color=BODY_FG)
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif col == "H":
                    c.value = val; c.fill = cf(bg)
                    c.font = Font(name="Arial", size=9, color=BODY_FG)
                    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
                elif col == "I":
                    if furl:
                        c.value = "Watch in Fathom"; c.hyperlink = furl
                        c.font = Font(name="Arial", size=9, color="3C3489", underline="single")
                    c.fill = cf(bg); c.alignment = Alignment(horizontal="center", vertical="center")
                elif col == "J":
                    if hsurl:
                        c.value = "View in HubSpot"; c.hyperlink = hsurl
                        c.font = Font(name="Arial", size=9, color="185FA5", underline="single")
                    c.fill = cf(bg); c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    c.value = val; c.fill = cf(bg)
                    c.font = Font(name="Arial", size=9, color=BODY_FG)
                    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

    for prod in ["GRO", "SERA", "SPF"]:
        prod_items = [f for f in all_feedback if f["product"] == prod]
        if not prod_items:
            continue
        color = PROD_COLOR_MAP.get(prod, ACCENT)
        wsd = wb.create_sheet(f"{prod} Detail")
        wsd.sheet_view.showGridLines = False
        wsd.column_dimensions["A"].width = 3
        for col, w in {"B":32,"C":20,"D":14,"E":14,"F":60,"G":18,"H":36}.items():
            wsd.column_dimensions[col].width = w
        wsd.merge_cells("B1:H1")
        wsd["B1"].value = f"{prod}  -  Customer Feedback Detail"
        wsd["B1"].font = Font(name="Arial", size=13, bold=True, color=HEADER_FG)
        wsd["B1"].fill = hf(color)
        wsd["B1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        wsd.row_dimensions[1].height = 32
        wsd.row_dimensions[2].height = 6
        seen_deals = []
        for fb in prod_items:
            key = (fb["dealName"], fb["pipeline"])
            if key not in seen_deals:
                seen_deals.append(key)
        next_row = 3
        for (deal_name, pipeline) in seen_deals:
            deal_items = [f for f in prod_items if f["dealName"] == deal_name]
            wsd.merge_cells(f"B{next_row}:H{next_row}")
            dh = wsd[f"B{next_row}"]
            dh.value = f"{deal_name}  -  {pipeline}"
            dh.font = Font(name="Arial", size=10, bold=True, color=HEADER_FG)
            dh.fill = hf(ACCENT)
            dh.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            wsd.row_dimensions[next_row].height = 20
            head = next_row + 1
            for col, lbl in zip(["B","C","D","E","F","G","H"],
                                 ["Deal","Source","Category","Sentiment","Feedback","Fathom Link","HubSpot"]):
                cell = wsd[f"{col}{head}"]
                cell.value = lbl
                cell.font = Font(name="Arial", size=9, bold=True, color=HEADER_FG)
                cell.fill = hf(MID_BG)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = bd()
            wsd.row_dimensions[head].height = 18
            for j, fb in enumerate(deal_items):
                r = head + 1 + j
                wsd.row_dimensions[r].height = 52
                bg = ROW_WHITE if j % 2 == 0 else ROW_ALT
                furl = fb.get("fathomUrl", "")
                hsurl = fb.get("hsUrl", "")
                for col, val in zip(["B","C","D","E","F","G","H"],
                                    [fb["dealName"], fb["source"], fb["category"],
                                     fb["sentiment"], fb["text"], furl, hsurl]):
                    cell = wsd[f"{col}{r}"]
                    cell.border = bd()
                    if col in ("C","D"):
                        cell.value = val; cell.fill = cf(FATHOM_BG)
                        cell.font = Font(name="Arial", size=9, color=BODY_FG)
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif col == "E":
                        cell.value = val; cell.fill = cf(SENTIMENT_FILL.get(val, ROW_ALT))
                        cell.font = Font(name="Arial", size=9, bold=True, color=BODY_FG)
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif col == "F":
                        cell.value = val; cell.fill = cf(bg)
                        cell.font = Font(name="Arial", size=9, color=BODY_FG)
                        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
                    elif col == "G":
                        if furl:
                            cell.value = "Watch in Fathom"; cell.hyperlink = furl
                            cell.font = Font(name="Arial", size=9, color="3C3489", underline="single")
                        cell.fill = cf(bg); cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif col == "H":
                        if hsurl:
                            cell.value = "HubSpot"; cell.hyperlink = hsurl
                            cell.font = Font(name="Arial", size=9, color="185FA5", underline="single")
                        cell.fill = cf(bg); cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        cell.value = val; cell.fill = cf(bg)
                        cell.font = Font(name="Arial", size=9, color=BODY_FG)
                        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            next_row = head + 1 + len(deal_items) + 1
            wsd.row_dimensions[next_row - 1].height = 10
    return wb


@app.route("/generate-report", methods=["POST"])
def generate_report():
    try:
        data = request.get_json(force=True)
        if not data:
            return jsonify({"error": "No JSON payload"}), 400
        week_end = data.get("weekEnd", "report")
        filename = f"Sense_Weekly_Product_Feedback_{week_end}.xlsx"
        wb = build_workbook(data)
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        encoded = base64.b64encode(buf.read()).decode("utf-8")
        return jsonify({"filename": filename, "data": encoded}), 200
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/health")
def health():
    return "ok", 200


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8080)
