import io
import math
import os
import sys
from flask import Flask, jsonify, render_template, request, send_file
import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")

app = Flask(__name__, template_folder=TEMPLATE_DIR)

# Unga folder-la irukkura exact Excel filename inga podunga
TEMPLATE_EXCEL = os.path.join(BASE_DIR, "Fire Water Pump Demand Sprink.xlsx")
OUTPUT_EXCEL = os.path.join(BASE_DIR, "Fire Water Pump Demand Sprink_Output.xlsx")
SHEET_NAME = "SPRINKLER SYSTEM"

HAZARD_COLS = {"light": "G", "ordinary": "H", "high": "I"}
LAST_CALCULATION = {"selected_hazard": "light", "results": {}}


def _to_float(val, default=0.0):
    try:
        if val is None or str(val).strip() == "":
            return default
        return float(str(val).strip())
    except (ValueError, TypeError):
        return default


def _recalc_excel_file(xlsx_path):
    """Windows Excel COM vachu ella formulas-um recalculate panni save pannum."""
    if not sys.platform.startswith("win"):
        print("[RECALC] Windows illa, COM skip pannuthu.")
        return False

    excel = None
    wb = None
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore

        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        abs_path = os.path.abspath(xlsx_path)
        wb = excel.Workbooks.Open(abs_path)
        excel.CalculateFullRebuild()
        wb.Save()
        wb.Close(SaveChanges=False)
        wb = None
        excel.Quit()
        excel = None
        print("[RECALC] Excel formulas successfully recalculated and saved!")
        return True
    except Exception as e:
        print(f"[RECALC] Excel COM failed: {e}")
        return False
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        try:
            import pythoncom  # type: ignore
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _calculate_metrics(occ, area, coverage, app_rate, k_factor, pressure, duration_hr):
    """Backup Python calculation (COM fail aana mattum use aagum)."""
    flow = app_rate * area
    sprinklers = (area / coverage) if coverage > 0 else 0.0
    actual_discharge = k_factor * math.sqrt(max(pressure, 0.0))
    theoretical_discharge = app_rate * coverage
    theoretical_total = theoretical_discharge * sprinklers
    actual_total = actual_discharge * sprinklers
    theoretical_m3hr = theoretical_total * 0.06
    actual_m3hr = actual_total * 0.06
    tank_capacity = actual_m3hr * duration_hr

    return {
        "occupancy": occ if occ else "-",
        "area": round(area, 2),
        "coverage": round(coverage, 2),
        "app_rate": round(app_rate, 2),
        "k": round(k_factor, 2),
        "pressure": round(pressure, 2),
        "duration": round(duration_hr, 2),
        "flow": round(flow, 2),
        "sprinklers": round(sprinklers, 2),
        "actual_discharge": round(actual_discharge, 2),
        "theoretical_discharge": round(theoretical_discharge, 2),
        "theoretical_total": round(theoretical_total, 2),
        "actual_total": round(actual_total, 2),
        "theoretical_m3hr": round(theoretical_m3hr, 2),
        "actual_m3hr": round(actual_m3hr, 2),
        "tank_capacity": round(tank_capacity, 2),
        "water_demand": round(actual_m3hr, 2),
    }


def write_and_read_excel(selected_hazard, payload):
    results = {}

    for h in HAZARD_COLS:
        active = h == selected_hazard
        occ = (payload.get(f"{h}_occupancy", "") or "") if active else ""
        area = _to_float(payload.get(f"{h}_area"), 0.0) if active else 0.0
        cov = _to_float(payload.get(f"{h}_coverage"), 0.0) if active else 0.0
        rate = _to_float(payload.get(f"{h}_app_rate"), 0.0) if active else 0.0
        k_val = _to_float(payload.get(f"{h}_k_factor"), 0.0) if active else 0.0
        press = _to_float(payload.get(f"{h}_min_pressure"), 0.0) if active else 0.0
        dur = _to_float(payload.get(f"{h}_duration"), 0.0) if active else 0.0
        results[h] = _calculate_metrics(occ, area, cov, rate, k_val, press, dur)

    if not os.path.exists(TEMPLATE_EXCEL):
        return results, f"Template not found at {TEMPLATE_EXCEL}"

    # 1. Input values & Formulas Excel-la write pannuthu
    wb = openpyxl.load_workbook(TEMPLATE_EXCEL)
    ws = wb[SHEET_NAME]
    wb.active = ws
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    for h, col in HAZARD_COLS.items():
        r = results[h]
        ws[f"{col}4"] = "" if r["occupancy"] == "-" else r["occupancy"]
        ws[f"{col}5"] = r["area"]
        ws[f"{col}6"] = r["coverage"]
        ws[f"{col}7"] = r["app_rate"]
        ws[f"{col}9"] = r["k"]
        ws[f"{col}10"] = r["pressure"]
        ws[f"{col}11"] = r["duration"]

        ws[f"{col}8"] = f"=IFERROR({col}5*{col}7, 0)"
        ws[f"{col}12"] = f"=IFERROR({col}5*{col}7, 0)"
        ws[f"{col}13"] = f"=IFERROR({col}5/{col}6, 0)"
        ws[f"{col}14"] = f"={col}9"
        ws[f"{col}15"] = f"=IFERROR({col}14*SQRT({col}10), 0)"
        ws[f"{col}16"] = f"=IFERROR({col}7*{col}6, 0)"
        ws[f"{col}17"] = f"=IFERROR({col}16*{col}13, 0)"
        ws[f"{col}18"] = f"=IFERROR({col}15*{col}13, 0)"
        ws[f"{col}20"] = f"=IFERROR({col}17*0.06, 0)"
        ws[f"{col}22"] = f"=IFERROR({col}18*0.06, 0)"
        ws[f"{col}24"] = f"=IFERROR({col}22*{col}11, 0)"
        ws[f"{col}26"] = f"={col}22"

    wb.save(OUTPUT_EXCEL)

    # 2. Excel COM open panni formula calculate panni save pannuthu
    recalc_ok = _recalc_excel_file(OUTPUT_EXCEL)

    # 3. Calculate aana real values-a Excel-la irundhu read pannuthu
    if recalc_ok and os.path.exists(OUTPUT_EXCEL):
        try:
            wb_val = openpyxl.load_workbook(OUTPUT_EXCEL, data_only=True)
            ws_val = wb_val[SHEET_NAME]
            for h, col in HAZARD_COLS.items():
                for key, row in [
                    ("flow", 8),
                    ("sprinklers", 13),
                    ("k", 14),
                    ("actual_discharge", 15),
                    ("theoretical_discharge", 16),
                    ("theoretical_total", 17),
                    ("actual_total", 18),
                    ("theoretical_m3hr", 20),
                    ("actual_m3hr", 22),
                    ("tank_capacity", 24),
                    ("water_demand", 26),
                ]:
                    v = ws_val[f"{col}{row}"].value
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        if not (math.isnan(v) or math.isinf(v)):
                            results[h][key] = round(float(v), 2)
            print(f"[EXCEL OUTPUT] {selected_hazard.upper()} calculated values:", results[selected_hazard])
        except Exception as e:
            print(f"[READ_VAL] Failed to read cached values: {e}")

    note = None if recalc_ok else "Excel COM failed. Ensure pywin32 is installed and MS Excel is available."
    return results, note


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/calculate", methods=["POST"])
def calculate():
    data = request.get_json(silent=True) or request.form.to_dict()
    raw_hazard = str(data.get("selected_hazard", "light")).strip().lower()
    selected_hazard = raw_hazard if raw_hazard in HAZARD_COLS else "light"

    results, excel_error = write_and_read_excel(selected_hazard, data)
    LAST_CALCULATION["selected_hazard"] = selected_hazard
    LAST_CALCULATION["results"] = results

    return jsonify({
        "status": "success",
        "selected_hazard": selected_hazard,
        "excel_error": excel_error,
        "results": results,
    })


@app.route("/download-excel")
def download_excel():
    target = OUTPUT_EXCEL if os.path.exists(OUTPUT_EXCEL) else TEMPLATE_EXCEL
    if not os.path.exists(target):
        return "Excel file not found", 404
    return send_file(
        target,
        as_attachment=True,
        download_name="Sprinkler_Demand_Result.xlsx",
        max_age=0,
    )


@app.route("/download-pdf")
def download_pdf():
    selected = LAST_CALCULATION.get("selected_hazard", "light")
    h = LAST_CALCULATION.get("results", {}).get(selected, {})

    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=A4)
        styles = getSampleStyleSheet()
        elements = [
            Paragraph("SPRINKLER SYSTEM WATER DEMAND - IS 15105:2021", styles["Title"]),
            Paragraph(f"Selected Hazard: {selected.upper()} HAZARD", styles["Heading2"]),
            Spacer(1, 12),
        ]

        data = [
            ["PARAMETER", "UNIT", "VALUE"],
            ["Type of Occupancy", "-", str(h.get("occupancy", "-"))],
            ["Assumed Maximum Area of Operation", "m²", str(h.get("area", 0))],
            ["Coverage per Sprinkler", "m²", str(h.get("coverage", 0))],
            ["Application Rate", "lpm/m²", str(h.get("app_rate", 0))],
            ["Selected K-Factor", "lpm/√bar", str(h.get("k", 0))],
            ["Minimum Pressure at Sprinkler", "kg/cm²", str(h.get("pressure", 0))],
            ["Duration of Pump Operation", "Hours", str(h.get("duration", 0))],
            ["Minimum Flow Rate", "LPM", str(h.get("flow", 0))],
            ["Total Number of Sprinklers", "No", str(h.get("sprinklers", 0))],
            ["Actual Discharge per Sprinkler", "LPM", str(h.get("actual_discharge", 0))],
            ["Theoretical Discharge per Sprinkler", "LPM", str(h.get("theoretical_discharge", 0))],
            ["Total Theoretical Flow", "LPM", str(h.get("theoretical_total", 0))],
            ["Total Actual Flow", "LPM", str(h.get("actual_total", 0))],
            ["Theoretical Flow (Total)", "m³/hr", str(h.get("theoretical_m3hr", 0))],
            ["Actual Flow (Total)", "m³/hr", str(h.get("actual_m3hr", 0))],
            ["Fire Water Storage Tank Capacity", "KL", str(h.get("tank_capacity", 0))],
            ["Water Demand for Sprinkler System", "m³/hr", str(h.get("water_demand", 0))],
        ]

        table = Table(data, colWidths=[270, 90, 120])
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#c62800")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("ALIGN", (1, 0), (-1, -1), "CENTER"),
            ("BACKGROUND", (0, 1), (-1, 7), colors.HexColor("#fff3e0")),
            ("BACKGROUND", (0, 8), (-1, -1), colors.HexColor("#e8f5e9")),
        ]))
        elements.append(table)
        doc.build(elements)
        buf.seek(0)
        return send_file(
            buf,
            mimetype="application/pdf",
            as_attachment=True,
            download_name=f"Sprinkler_{selected}_Result.pdf",
        )
    except ImportError:
        return "Install reportlab (`pip install reportlab`) for PDF download.", 500


if __name__ == "__main__":
    app.run(debug=True)