from flask import Flask, jsonify, render_template, request, send_file
from pathlib import Path
import csv
from datetime import datetime
from io import BytesIO

app = Flask(__name__)

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

ATTENDANCE_FILE = DATA_DIR / "attendance_records.csv"

try:
    from openpyxl import Workbook
except ImportError:
    Workbook = None

DEFAULT_SCHOOLS = [
    {"school_name": "Adams High School", "enrollment": 1820, "attendance_rate": 93.2, "risk": "Low Risk", "status": "OK"},
    {"school_name": "Clay High School", "enrollment": 1650, "attendance_rate": 91.8, "risk": "Low Risk", "status": "OK"},
    {"school_name": "Riley High School", "enrollment": 1710, "attendance_rate": 89.4, "risk": "Moderate", "status": "OK"},
    {"school_name": "Washington High School", "enrollment": 1530, "attendance_rate": 78.3, "risk": "High Risk", "status": "Review"},
    {"school_name": "Dickinson Fine Arts", "enrollment": 620, "attendance_rate": 84.1, "risk": "Moderate", "status": "Monitor"},
    {"school_name": "Marquette Montessori", "enrollment": 540, "attendance_rate": 92.6, "risk": "Low Risk", "status": "OK"},
    {"school_name": "Muessel Elementary", "enrollment": 480, "attendance_rate": 83.7, "risk": "Moderate", "status": "Monitor"},
    {"school_name": "Lincoln Elementary", "enrollment": 510, "attendance_rate": 90.1, "risk": "Low Risk", "status": "OK"},
    {"school_name": "Thomas Jefferson Middle", "enrollment": 960, "attendance_rate": 87.2, "risk": "Low Risk", "status": "OK"},
]

DEFAULT_STUDENTS = [
    {"student_id": "SB-10291", "student_name": "Aaliyah Johnson", "school_name": "Washington High School", "attendance_rate": 71.2, "absences": 28, "trend": "down", "risk": "High Risk"},
    {"student_id": "SB-10834", "student_name": "Marcus Williams", "school_name": "Washington High School", "attendance_rate": 76.4, "absences": 23, "trend": "stable", "risk": "High Risk"},
    {"student_id": "SB-11042", "student_name": "Sofia Rodriguez", "school_name": "Riley High School", "attendance_rate": 84.9, "absences": 15, "trend": "up", "risk": "Moderate"},
    {"student_id": "SB-11208", "student_name": "James Chen", "school_name": "Adams High School", "attendance_rate": 96.1, "absences": 4, "trend": "up", "risk": "On Track"},
    {"student_id": "SB-11390", "student_name": "Priya Patel", "school_name": "Marquette Montessori", "attendance_rate": 98.2, "absences": 2, "trend": "stable", "risk": "On Track"},
    {"student_id": "SB-11451", "student_name": "DeShawn Harris", "school_name": "Washington High School", "attendance_rate": 68.0, "absences": 31, "trend": "down", "risk": "High Risk"},
    {"student_id": "SB-11560", "student_name": "Emma Martinez", "school_name": "Clay High School", "attendance_rate": 91.3, "absences": 9, "trend": "stable", "risk": "On Track"},
    {"student_id": "SB-11620", "student_name": "Tyrese Brown", "school_name": "Muessel Elementary", "attendance_rate": 82.1, "absences": 18, "trend": "down", "risk": "Moderate"},
    {"student_id": "SB-11700", "student_name": "Hannah Kim", "school_name": "Lincoln Elementary", "attendance_rate": 95.4, "absences": 5, "trend": "up", "risk": "On Track"},
    {"student_id": "SB-11782", "student_name": "Carlos Vega", "school_name": "Thomas Jefferson Middle", "attendance_rate": 86.3, "absences": 14, "trend": "stable", "risk": "Moderate"},
]

def ensure_attendance_file():
    if not ATTENDANCE_FILE.exists():
        with open(ATTENDANCE_FILE, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["saved_at", "date", "school", "student", "status", "note"])

def load_schools():
    path = DATA_DIR / "schools.csv"
    if not path.exists():
        return DEFAULT_SCHOOLS
    rows = []
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            rows.append({
                "school_name": row["school_name"],
                "enrollment": int(row["enrollment"]),
                "attendance_rate": float(row["attendance_rate"]),
                "risk": row["risk"],
                "status": row["status"],
            })
    return rows

def load_students():
    path = DATA_DIR / "students.csv"
    if not path.exists():
        return DEFAULT_STUDENTS
    rows = []
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            rows.append({
                "student_id": row["student_id"],
                "student_name": row["student_name"],
                "school_name": row["school_name"],
                "attendance_rate": float(row["attendance_rate"]),
                "absences": int(row["absences"]),
                "trend": row["trend"],
                "risk": row["risk"],
            })
    return rows

def build_dashboard_context():
    schools = load_schools()
    students = load_students()
    total_students = sum(s["enrollment"] for s in schools)
    weighted_attendance = round(sum(s["attendance_rate"] * s["enrollment"] for s in schools) / total_students, 1)
    at_risk_schools = sum(1 for s in schools if s["attendance_rate"] < 85)
    absent_today = sum(round(s["enrollment"] * (100 - s["attendance_rate"]) / 100) for s in schools)
    chronic_absent_pct = round((sum(1 for s in students if s["attendance_rate"] < 90) / max(len(students), 1)) * 100, 1)
    top_risk_schools = sorted(schools, key=lambda x: x["attendance_rate"])[:3]
    top_risk_students = sorted(students, key=lambda x: x["attendance_rate"])[:5]
    return {
        "schools": schools,
        "students": students,
        "summary": {
            "district_attendance": weighted_attendance,
            "at_risk_schools": at_risk_schools,
            "total_students": total_students,
            "absent_today": absent_today,
            "chronic_absent_pct": chronic_absent_pct,
        },
        "top_risk_schools": top_risk_schools,
        "top_risk_students": top_risk_students,
    }

def generate_rule_based_answer(message: str) -> str:
    ctx = build_dashboard_context()
    q = message.lower()

    s = ctx["summary"]
    top_school = ctx["top_risk_schools"][0]
    students = ctx["top_risk_students"]

    if "summary" in q or "leadership" in q:
        return f"""
District attendance is currently {s['district_attendance']}% across {s['total_students']:,} students.

There are {s['at_risk_schools']} schools below the 85% funding threshold.

⚠️ Highest Risk:
{top_school['school_name']} is at {top_school['attendance_rate']}%, which is below the 80% critical level.

📊 Key Insight:
Chronic absenteeism is trending at {s['chronic_absent_pct']}%.

🎯 Recommendation:
Prioritize intervention at {top_school['school_name']} and monitor borderline schools weekly.
"""

    if "which schools" in q or "attention" in q:
        return f"""
Top priority schools:
1. {ctx['top_risk_schools'][0]['school_name']} (Critical)
2. {ctx['top_risk_schools'][1]['school_name']} (At Risk)
3. {ctx['top_risk_schools'][2]['school_name']} (Monitor)

Focus should be on schools below 85% attendance.
"""

    if "students" in q or "chronic" in q:
        return f"""
High-risk students include:
- {students[0]['student_name']}
- {students[1]['student_name']}
- {students[2]['student_name']}

These students show repeated absence patterns and require intervention.
"""

    if "washington" in q:
        return """
Washington High School is declining due to sustained attendance below 80%.

This indicates:
- systemic absenteeism
- possible disengagement or external factors

Action:
- Principal-level intervention
- Daily monitoring
- Parent outreach programs
"""

    if "forecast" in q or "risk" in q:
        return f"""
30-day outlook:

⚠️ {ctx['top_risk_schools'][0]['school_name']} → High closure risk  
⚠️ {ctx['top_risk_schools'][1]['school_name']} → Funding risk  
⚠️ {ctx['top_risk_schools'][2]['school_name']} → Borderline  

Recommendation:
Immediate action required for schools below 80%.
"""

    return "I can help analyze attendance, identify risk, and suggest interventions. Try asking for a summary or risk analysis."

def build_forecast_payload():
    ctx = build_dashboard_context()
    target = sorted(ctx["schools"], key=lambda x: x["attendance_rate"])[:3]
    weeks = ["Week 1", "Week 2", "Week 3", "Week 4"]
    school_series = []
    for school in target:
        base = school["attendance_rate"]
        if school["school_name"] == "Washington High School":
            series = [round(base + x, 1) for x in [0.0, 0.4, 0.8, 1.1]]
            funding_risk = 1280000
            scenario = "Critical"
            forecast_text = "Likely to remain below 80% without intervention."
            action = "Launch principal review, family outreach, and daily attendance huddle."
        elif school["school_name"] == "Muessel Elementary":
            series = [round(base + x, 1) for x in [0.0, 0.5, 0.7, 1.0]]
            funding_risk = 430000
            scenario = "Warning"
            forecast_text = "May recover above 85% with targeted intervention."
            action = "Focus on chronic-risk students and weekly counselor monitoring."
        else:
            series = [round(base + x, 1) for x in [0.0, 0.3, 0.5, 0.7]]
            funding_risk = 390000
            scenario = "Warning"
            forecast_text = "Borderline school likely to hover near the funding threshold."
            action = "Increase family engagement and review homeroom-level patterns."
        school_series.append({
            "name": school["school_name"],
            "current_rate": school["attendance_rate"],
            "weekly_forecast": series,
            "scenario": scenario,
            "estimated_funding_risk": funding_risk,
            "forecast_text": forecast_text,
            "recommended_action": action,
        })
    return {
        "weeks": weeks,
        "school_series": school_series,
        "summary_cards": {
            "highest_risk_school": school_series[0]["name"],
            "estimated_total_funding_risk": sum(s["estimated_funding_risk"] for s in school_series),
            "schools_below_85_projected": sum(1 for s in school_series if s["weekly_forecast"][-1] < 85),
            "schools_below_80_projected": sum(1 for s in school_series if s["weekly_forecast"][-1] < 80),
        },
        "narrative": f"Over the next 30 days, {school_series[0]['name']} remains the highest closure-risk school. {school_series[1]['name']} and {school_series[2]['name']} should also be monitored because they are below or near the 85% funding threshold."
    }

@app.route("/")
def home():
    return render_template("index.html")

@app.route("/api/chat", methods=["POST"])
def api_chat():
    payload = request.get_json(force=True)
    return jsonify({"answer": generate_rule_based_answer(payload.get("message", "").strip()), "mode": "rule_based"})

@app.route("/api/risk-forecast", methods=["GET"])
def api_risk_forecast():
    return jsonify(build_forecast_payload())

@app.route("/api/health", methods=["GET"])
def api_health():
    return jsonify({"status": "ok", "data_source": "csv_or_demo", "ai_mode": "rule_based"})

@app.route("/api/dashboard-data", methods=["GET"])
def api_dashboard_data():
    ctx = build_dashboard_context()
    alerts = []
    for school in sorted(ctx["schools"], key=lambda x: x["attendance_rate"]):
        if school["attendance_rate"] < 80:
            alerts.append({"level": "critical", "message": f"{school['school_name']} is below the 80% critical threshold and requires immediate district review."})
        elif school["attendance_rate"] < 85:
            alerts.append({"level": "warning", "message": f"{school['school_name']} is below the 85% funding threshold and should be monitored closely."})
    return jsonify({
        "title": "SBCSC Attendance & Risk Tool",
        "subtitle": "South Bend Community School Corporation",
        "school_year": "2025–26",
        "as_of": "Today, April 16, 2026",
        "updated_at": "2026-04-16T09:45:00Z",
        "source": "csv" if (DATA_DIR / "schools.csv").exists() else "demo",
        "summary": ctx["summary"],
        "alerts": alerts,
        "schools": [{
            "name": s["school_name"],
            "enrollment": s["enrollment"],
            "present": round(s["enrollment"] * s["attendance_rate"] / 100),
            "rate": s["attendance_rate"],
            "risk": s["risk"],
            "status": s["status"],
            "trend": [max(75, round(s["attendance_rate"] + delta, 1)) for delta in [-1.2, -0.6, -0.3, 0.0, 0.2, 0.1, 0.0]]
        } for s in ctx["schools"]]
    })

@app.route("/api/save-attendance", methods=["POST"])
def save_attendance():
    ensure_attendance_file()
    payload = request.get_json(force=True)
    rows = payload.get("rows", [])
    school = payload.get("school", "Unknown School")
    date = payload.get("date", datetime.now().strftime("%Y-%m-%d"))
    saved_at = datetime.now().isoformat(timespec="seconds")
    with open(ATTENDANCE_FILE, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row in rows:
            writer.writerow([saved_at, date, school, row.get("student", ""), row.get("status", ""), row.get("note", "")])
    return jsonify({"status": "saved", "rows_received": len(rows), "message": f"Attendance saved successfully to {ATTENDANCE_FILE.name}."})

@app.route("/api/attendance-records", methods=["GET"])
def attendance_records():
    ensure_attendance_file()
    school = request.args.get("school", "").strip()
    date = request.args.get("date", "").strip()
    records = []
    with open(ATTENDANCE_FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            if school and row["school"] != school:
                continue
            if date and row["date"] != date:
                continue
            records.append(row)
    return jsonify({"file": ATTENDANCE_FILE.name, "count": len(records), "records": records})

@app.route("/api/export-attendance", methods=["GET"])
def export_attendance():
    ensure_attendance_file()
    if Workbook is None:
        return jsonify({"error": "openpyxl is not installed. Run pip install openpyxl"}), 500
    school = request.args.get("school", "").strip()
    date = request.args.get("date", "").strip()
    records = []
    with open(ATTENDANCE_FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            if school and row["school"] != school:
                continue
            if date and row["date"] != date:
                continue
            records.append(row)
    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance"
    headers = ["saved_at", "date", "school", "student", "status", "note"]
    ws.append(headers)
    for row in records:
        ws.append([row[h] for h in headers])
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    filename_parts = ["attendance"]
    if school:
        filename_parts.append(school.replace(" ", "_"))
    if date:
        filename_parts.append(date)
    return send_file(output, as_attachment=True, download_name="_".join(filename_parts) + ".xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == "__main__":
    ensure_attendance_file()
    app.run(debug=True, port=5000)
