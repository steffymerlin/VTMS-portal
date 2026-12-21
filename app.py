
from flask import Flask, request, jsonify, render_template, send_file, session
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, timedelta, timezone
from pathlib import Path
from functools import wraps
import sqlite3, json, math, secrets, io, csv, os, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

BASE = Path(__file__).resolve().parent
DB_PATH = Path(os.environ.get("VTMS_DB_PATH", BASE / "data" / "vtms_demo.sqlite3"))
CONFIG_PATH = BASE / "data" / "locations.json"
app = Flask(__name__)
app.secret_key = os.environ.get("VTMS_SECRET_KEY", "CHANGE-ME-DEMO-SECRET")
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = os.environ.get("VTMS_HTTPS", "0") == "1"
DEMO_MODE = os.environ.get("VTMS_DEMO_MODE", "1") == "1"
OTP_TTL_SECONDS = int(os.environ.get("VTMS_OTP_TTL_SECONDS", "300"))
MAX_ACCURACY_METERS = 100
MAX_READING_AGE_SECONDS = 180

SEED_EMPLOYEES = [
    {"employee_id":"DEMO1001","name":"Aarav Kumar","designation":"SAP Consultant","bu":"EOG","project":"KSA Deployment - Demo","from_city":"Chennai, India","to_city":"Riyadh, Saudi Arabia","address":"Chennai (employee-entered/current address not captured)","country":"Saudi Arabia","start":"2026-12-01","end":"2027-02-28","client_locations":[{"name":"Shymala Towers (DEMO geofence)","lat":13.0827,"lon":80.2707,"radius":250}],"offshore":{"name":"Chennai Approved Offshore Base (DEMO)","lat":13.0067,"lon":80.2206,"radius":500}},
    {"employee_id":"DEMO1002","name":"Meera S","designation":"HR Analyst","bu":"Shared Services","project":"HR Operations - Demo","from_city":"Chennai, India","to_city":"Dubai, UAE","address":"Chennai (demo address)","country":"UAE","start":"2026-12-10","end":"2027-03-10","client_locations":[{"name":"Dubai Client Office (DEMO)","lat":25.2048,"lon":55.2708,"radius":250}],"offshore":{"name":"Chennai Offshore Base (DEMO)","lat":13.0067,"lon":80.2206,"radius":500}},
    {"employee_id":"DEMO1003","name":"Nikhil Raj","designation":"Project Coordinator","bu":"BPS","project":"Qatar Project - Demo","from_city":"Chennai, India","to_city":"Doha, Qatar","address":"Chennai (demo address)","country":"Qatar","start":"2026-12-15","end":"2027-01-31","client_locations":[{"name":"Doha Client Site (DEMO)","lat":25.2854,"lon":51.5310,"radius":250}],"offshore":{"name":"Chennai Offshore Base (DEMO)","lat":13.0067,"lon":80.2206,"radius":500}},
    {"employee_id":"DEMO1004","name":"Divya R","designation":"Business Analyst","bu":"Public Sector","project":"Public Sector - Demo","from_city":"Chennai, India","to_city":"Muscat, Oman","address":"Chennai (demo address)","country":"Oman","start":"2026-12-20","end":"2027-02-15","client_locations":[{"name":"Muscat Client Site (DEMO)","lat":23.5880,"lon":58.3829,"radius":250}],"offshore":{"name":"Chennai Offshore Base (DEMO)","lat":13.0067,"lon":80.2206,"radius":500}},
    {"employee_id":"DEMO1005","name":"Rahul P","designation":"Technical Consultant","bu":"Aviation","project":"Aviation - Demo","from_city":"Chennai, India","to_city":"Manama, Bahrain","address":"Chennai (demo address)","country":"Bahrain","start":"2026-12-22","end":"2027-03-22","client_locations":[{"name":"Manama Client Site (DEMO)","lat":26.2285,"lon":50.5860,"radius":250}],"offshore":{"name":"Chennai Offshore Base (DEMO)","lat":13.0067,"lon":80.2206,"radius":500}}
]

def now_iso():
    return datetime.now(timezone.utc).isoformat()

def db():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys=ON")
    return con

def load_locations():
    if CONFIG_PATH.exists():
        return json.loads(CONFIG_PATH.read_text())
    return {"max_accuracy_m":MAX_ACCURACY_METERS,"max_age_seconds":MAX_READING_AGE_SECONDS,"employees":SEED_EMPLOYEES}

def init_db():
    con=db()
    con.executescript("""
    CREATE TABLE IF NOT EXISTS employees(
      employee_id TEXT PRIMARY KEY, name TEXT NOT NULL, designation TEXT, bu TEXT,
      project TEXT, from_city TEXT, to_city TEXT, address TEXT, country TEXT,
      start_date TEXT, end_date TEXT, client_locations TEXT, offshore TEXT
    );
    CREATE TABLE IF NOT EXISTS location_master(
      employee_id TEXT PRIMARY KEY REFERENCES employees(employee_id),
      status TEXT NOT NULL DEFAULT 'Pending', previous_status TEXT,
      location_name TEXT, latitude REAL, longitude REAL, accuracy REAL, captured_at TEXT,
      expected_type TEXT, matched_location TEXT, mobile_verified INTEGER NOT NULL DEFAULT 0,
      event_ref TEXT, timesheet_status TEXT NOT NULL DEFAULT 'Disabled',
      review_flag INTEGER NOT NULL DEFAULT 0, review_status TEXT NOT NULL DEFAULT 'Not required',
      created_at TEXT NOT NULL, updated_at TEXT NOT NULL, audit_actor TEXT
    );
    CREATE TABLE IF NOT EXISTS verification_history(
      id INTEGER PRIMARY KEY AUTOINCREMENT, employee_id TEXT NOT NULL,
      status TEXT NOT NULL, previous_status TEXT, location_name TEXT,
      latitude REAL, longitude REAL, accuracy REAL, captured_at TEXT,
      expected_type TEXT, matched_location TEXT, mobile_verified INTEGER,
      event_ref TEXT, timesheet_status TEXT, review_flag INTEGER,
      review_status TEXT, created_at TEXT, audit_actor TEXT
    );
    CREATE TABLE IF NOT EXISTS otp_sessions(
      token TEXT PRIMARY KEY, employee_id TEXT NOT NULL, phone_hash TEXT NOT NULL,
      otp_hash TEXT NOT NULL, expires_at TEXT NOT NULL, verified INTEGER DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS travel_events(
      event_ref TEXT PRIMARY KEY, employee_id TEXT NOT NULL, event_type TEXT NOT NULL,
      trigger_rule TEXT NOT NULL, event_date TEXT, notes TEXT, created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS visa_cases(
      case_id TEXT PRIMARY KEY, employee_id TEXT NOT NULL, country TEXT NOT NULL,
      visa_type TEXT NOT NULL, kebs_approved INTEGER DEFAULT 0,
      deputation_signed INTEGER DEFAULT 0, current_stage TEXT NOT NULL,
      status TEXT NOT NULL, updated_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS audit_log(
      id INTEGER PRIMARY KEY AUTOINCREMENT, actor TEXT, action TEXT,
      entity_id TEXT, detail TEXT, created_at TEXT NOT NULL
    );
    """)
    configured = load_locations().get("employees") or SEED_EMPLOYEES
    for e in configured:
        con.execute("""INSERT OR IGNORE INTO employees VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        (e["employee_id"],e["name"],e["designation"],e["bu"],e["project"],e["from_city"],e["to_city"],e["address"],e["country"],e.get("start_date", e.get("start")),e.get("end_date", e.get("end")),json.dumps(e["client_locations"]),json.dumps(e["offshore"])))
        con.execute("""INSERT OR IGNORE INTO location_master(employee_id,status,timesheet_status,created_at,updated_at)
                       VALUES(?,'Pending','Disabled',?,?)""",(e["employee_id"],now_iso(),now_iso()))
    con.commit(); con.close()

def audit(action, entity_id, detail=""):
    con=db(); con.execute("INSERT INTO audit_log(actor,action,entity_id,detail,created_at) VALUES(?,?,?,?,?)",
                          (session.get("role","demo-employee"),action,entity_id,detail,now_iso())); con.commit(); con.close()

def get_employee(emp_id):
    con=db(); row=con.execute("SELECT * FROM employees WHERE employee_id=?",(emp_id,)).fetchone(); con.close()
    if not row: return None
    d=dict(row); d["client_locations"]=json.loads(d["client_locations"]); d["offshore"]=json.loads(d["offshore"]); return d

def haversine(lat1,lon1,lat2,lon2):
    r=6371000
    p1,p2=math.radians(lat1),math.radians(lat2)
    dp=math.radians(lat2-lat1); dl=math.radians(lon2-lon1)
    a=math.sin(dp/2)**2+math.cos(p1)*math.cos(p2)*math.sin(dl/2)**2
    return 2*r*math.asin(math.sqrt(a))

def classify(emp, lat, lon, accuracy, captured_at, config):
    try:
        ts=datetime.fromisoformat(captured_at.replace("Z","+00:00"))
        if ts.tzinfo is None: ts=ts.replace(tzinfo=timezone.utc)
        age=(datetime.now(timezone.utc)-ts.astimezone(timezone.utc)).total_seconds()
    except Exception:
        return ("Mismatch","Invalid timestamp",None,"Invalid or stale GPS reading")
    if accuracy is None or accuracy < 0 or accuracy > config.get("max_accuracy_m",MAX_ACCURACY_METERS):
        return ("Mismatch","Accuracy threshold",None,"GPS accuracy is outside the configured threshold")
    if age < -30 or age > config.get("max_age_seconds",MAX_READING_AGE_SECONDS):
        return ("Mismatch","Freshness threshold",None,"GPS reading is stale or timestamp is in the future")
    for loc in emp["client_locations"]:
        dist=haversine(lat,lon,loc["lat"],loc["lon"])
        if dist <= loc["radius"]:
            return ("Onsite verified","Onsite",loc["name"],"Within approved client geofence")
    off=emp["offshore"]
    if off:
        dist=haversine(lat,lon,off["lat"],off["lon"])
        if dist <= off["radius"]:
            return ("Offshore verified","Offshore",off["name"],"Within explicitly approved offshore geofence")
    return ("Mismatch","No approved match",None,"Outside all approved onsite and offshore geofences")

def require_employee(emp_id):
    e=get_employee(emp_id)
    if not e: return None
    return e

@app.route("/")
def index():
    return render_template("index.html", demo=DEMO_MODE)

@app.get("/api/employees")
def employees():
    con=db(); rows=con.execute("SELECT employee_id,name,designation,bu,project,from_city,to_city,address,country,start_date,end_date,client_locations,offshore FROM employees ORDER BY employee_id").fetchall(); con.close()
    out=[]
    for r in rows:
        x=dict(r); x["client_locations"]=json.loads(x["client_locations"]); x["offshore"]=json.loads(x["offshore"]); out.append(x)
    return jsonify({"mode":"DEMO" if DEMO_MODE else "PRODUCTION","employees":out,"count":len(out),"source":"local demo seed; replace with authorized employee master API in production"})

@app.post("/api/otp/send")
def send_otp():
    data=request.get_json(force=True); emp_id=data.get("employee_id",""); phone=(data.get("phone") or "").strip()
    if not require_employee(emp_id): return jsonify(error="Select a valid employee."),400
    if not re.fullmatch(r"\+[1-9]\d{7,14}",phone): return jsonify(error="Enter a valid mobile number with country code, e.g. +919876543210."),400
    otp=f"{secrets.randbelow(1000000):06d}"
    token=secrets.token_urlsafe(24)
    con=db(); con.execute("INSERT INTO otp_sessions(token,employee_id,phone_hash,otp_hash,expires_at) VALUES(?,?,?,?,?)",
       (token,emp_id,generate_password_hash(phone),generate_password_hash(otp),(datetime.now(timezone.utc)+timedelta(seconds=OTP_TTL_SECONDS)).isoformat()))
    con.commit(); con.close()
    audit("OTP_ISSUED",emp_id,"Demo OTP issued; phone not stored in clear text")
    response={"token":token,"expires_in":OTP_TTL_SECONDS,"message":"Simulated OTP generated. SMS provider is not connected."}
    if DEMO_MODE: response["demo_otp"]=otp
    return jsonify(response)

@app.post("/api/otp/verify")
def verify_otp():
    data=request.get_json(force=True); token=data.get("token",""); code=data.get("otp","")
    con=db(); row=con.execute("SELECT * FROM otp_sessions WHERE token=?",(token,)).fetchone()
    if not row: con.close(); return jsonify(error="OTP session not found. Send a new OTP."),400
    if datetime.fromisoformat(row["expires_at"]) < datetime.now(timezone.utc):
        con.execute("DELETE FROM otp_sessions WHERE token=?",(token,)); con.commit(); con.close()
        return jsonify(error="OTP expired. Send a new OTP."),400
    if not check_password_hash(row["otp_hash"],code):
        con.close(); return jsonify(error="Incorrect OTP. Please try again."),400
    con.execute("UPDATE otp_sessions SET verified=1 WHERE token=?",(token,)); con.commit(); con.close()
    session["otp_verified"]={row["employee_id"]:token}
    audit("OTP_VERIFIED",row["employee_id"],"Mobile verification confirmed")
    return jsonify(message="Mobile number verified. GPS verification is now enabled.")

@app.post("/api/verify-location")
def verify_location():
    data=request.get_json(force=True); emp_id=data.get("employee_id"); token=data.get("otp_token")
    if session.get("otp_verified",{}).get(emp_id)!=token: return jsonify(error="Verify the mobile number using OTP before GPS verification."),403
    con=db(); otp=con.execute("SELECT verified,employee_id FROM otp_sessions WHERE token=?",(token,)).fetchone(); con.close()
    if not otp or not otp["verified"] or otp["employee_id"]!=emp_id: return jsonify(error="OTP verification is not valid. Please verify again."),403
    emp=require_employee(emp_id)
    if not emp: return jsonify(error="Employee not found."),404
    try:
        lat=float(data["latitude"]); lon=float(data["longitude"]); acc=float(data["accuracy"]); captured=data["timestamp"]
        if not (-90<=lat<=90 and -180<=lon<=180): raise ValueError()
    except Exception: return jsonify(error="GPS payload is invalid. Capture location again."),400
    cfg=load_locations()
    status,expected,matched,reason=classify(emp,lat,lon,acc,captured,cfg)
    timesheet="Onsite enabled" if status=="Onsite verified" else ("Offshore enabled" if status=="Offshore verified" else "Disabled")
    review=1 if status=="Mismatch" else 0
    con=db(); old=con.execute("SELECT status FROM location_master WHERE employee_id=?",(emp_id,)).fetchone()
    previous=old["status"] if old else "Pending"
    con.execute("""UPDATE location_master SET previous_status=?,status=?,location_name=?,latitude=?,longitude=?,accuracy=?,captured_at=?,expected_type=?,matched_location=?,mobile_verified=1,event_ref=?,timesheet_status=?,review_flag=?,review_status=?,updated_at=?,audit_actor=? WHERE employee_id=?""",
      (previous,status,matched or "Unmatched GPS location",lat,lon,acc,captured,expected,matched, data.get("event_ref"),timesheet,review,"Pending RMG/VTMS review" if review else "Not required",now_iso(),session.get("role","demo-employee"),emp_id))
    con.execute("""INSERT INTO verification_history(employee_id,status,previous_status,location_name,latitude,longitude,accuracy,captured_at,expected_type,matched_location,mobile_verified,event_ref,timesheet_status,review_flag,review_status,created_at,audit_actor)
      VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",(emp_id,status,previous,matched or "Unmatched GPS location",lat,lon,acc,captured,expected,matched,1,data.get("event_ref"),timesheet,review,"Pending RMG/VTMS review" if review else "Not required",now_iso(),session.get("role","demo-employee")))
    con.commit(); con.close(); audit("LOCATION_VERIFIED",emp_id,status+"; "+reason)
    return jsonify(status=status,reason=reason,matched_location=matched,timesheet_status=timesheet,review_status="Pending RMG/VTMS review" if review else "Not required",previous_status=previous)

@app.post("/api/travel-event")
def travel_event():
    d=request.get_json(force=True); emp_id=d.get("employee_id"); kind=d.get("event_type")
    allowed=["Cancellation","Postponement","Return travel","Deployment change","Rescheduling","No-show"]
    if kind not in allowed: return jsonify(error="Unsupported travel event."),400
    if not require_employee(emp_id): return jsonify(error="Employee not found."),404
    event_ref="EVT-"+secrets.token_hex(4).upper()
    con=db(); con.execute("INSERT INTO travel_events VALUES(?,?,?,?,?,?,?)",(event_ref,emp_id,kind,d.get("trigger_rule","actual arrival"),d.get("event_date"),d.get("notes",""),now_iso()))
    row=con.execute("SELECT status FROM location_master WHERE employee_id=?",(emp_id,)).fetchone()
    previous=row["status"]
    con.execute("""UPDATE location_master SET previous_status=?,status='Re-verification required',timesheet_status='Disabled',review_flag=1,review_status='Pending RMG/VTMS review',event_ref=?,updated_at=?,audit_actor=? WHERE employee_id=?""",(previous,event_ref,now_iso(),session.get("role","demo-employee"),emp_id))
    con.commit(); con.close(); audit("TRAVEL_EVENT",emp_id,kind+" "+event_ref)
    return jsonify(message="Travel/deployment event saved. Previous location decision invalidated; timesheet disabled until reverification.",event_ref=event_ref,status="Re-verification required")

@app.get("/api/master")
def master():
    bu=request.args.get("bu","All")
    con=db(); rows=con.execute("""SELECT e.*,m.status,m.previous_status,m.location_name,m.latitude,m.longitude,m.accuracy,m.captured_at,m.expected_type,m.matched_location,m.timesheet_status,m.review_flag,m.review_status,m.updated_at,m.event_ref
    FROM employees e LEFT JOIN location_master m ON e.employee_id=m.employee_id ORDER BY e.employee_id""").fetchall(); con.close()
    out=[]
    for r in rows:
        x=dict(r); x["client_locations"]=json.loads(x["client_locations"]); x["offshore"]=json.loads(x["offshore"])
        if bu!="All" and x["bu"]!=bu: continue
        out.append(x)
    return jsonify(out)

@app.post("/api/timesheet/submit")
def timesheet_submit():
    d=request.get_json(force=True); emp_id=d.get("employee_id"); kind=d.get("type")
    con=db(); row=con.execute("SELECT status,timesheet_status FROM location_master WHERE employee_id=?",(emp_id,)).fetchone()
    if not row: con.close(); return jsonify(error="Employee location master record not found."),404
    allowed=(kind=="Onsite" and row["status"]=="Onsite verified") or (kind=="Offshore" and row["status"]=="Offshore verified")
    if not allowed: con.close(); return jsonify(error="Timesheet submission blocked: current location verification does not authorize this timesheet."),403
    audit("TIMESHEET_SUBMISSION",emp_id,kind+" timesheet accepted in demo endpoint")
    con.close()
    return jsonify(message=kind+" timesheet submission accepted by demo eligibility endpoint. This is not a live KEBS timesheet integration.")

@app.get("/api/export/<fmt>")
def export(fmt):
    rows=master().get_json()
    headers=["Employee ID","Employee Name","Designation","BU","Project","Travelling From","Travelling To","Current Address","Deployment Country","Deployment Start","Deployment End","Approved Onsite Locations","Approved Offshore Base","Verification Status","Previous Status","Verified Location","Latitude","Longitude","Accuracy (m)","GPS Timestamp","Expected Location Type","Matched Location","Timesheet Status","Review Flag","Review Status","Last Updated","Travel Event Reference"]
    data=[]
    for x in rows:
        data.append([x["employee_id"],x["name"],x["designation"],x["bu"],x["project"],x["from_city"],x["to_city"],x["address"],x["country"],x["start_date"],x["end_date"],"; ".join(l["name"] for l in x["client_locations"]),x["offshore"]["name"],x.get("status") or "Pending",x.get("previous_status"),x.get("location_name"),x.get("latitude"),x.get("longitude"),x.get("accuracy"),x.get("captured_at"),x.get("expected_type"),x.get("matched_location"),x.get("timesheet_status") or "Disabled","Yes" if x.get("review_flag") else "No",x.get("review_status"),x.get("updated_at"),x.get("event_ref")])
    if fmt=="csv":
        s=io.StringIO(); w=csv.writer(s); w.writerow(headers); w.writerows(data)
        return app.response_class("\ufeff"+s.getvalue(),mimetype="text/csv",headers={"Content-Disposition":"attachment; filename=vtms_employee_location_master.csv"})
    if fmt=="xlsx":
        wb=Workbook(); ws=wb.active; ws.title="Employee Location Master"; ws.append(headers)
        for row in data: ws.append(row)
        for c in ws[1]:
            c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="17365D"); c.alignment=Alignment(wrap_text=True)
        ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        for col in ws.columns:
            letter=col[0].column_letter
            ws.column_dimensions[letter].width=min(34,max(14,max(len(str(c.value or "")) for c in col)+2))
        b=io.BytesIO(); wb.save(b); b.seek(0)
        return send_file(b,as_attachment=True,download_name="vtms_employee_location_master.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    return jsonify(error="Unsupported export format."),400

@app.get("/api/visa/workflow")
def visa_workflow():
    return jsonify({
      "mandatory_gate":["KEBS VTMS approval","Signed deputation"],
      "ksa_business_visa":[
        {"stage":"Degree attestation","indicative_sla":"1–2 business days","documents":"Degree certificate, passport, passport photocopy (white background)"},
        {"stage":"LOI creation and chambering","indicative_sla":"1–2 business days","documents":"Letter of Invitation"},
        {"stage":"COC and covering documents","indicative_sla":"0.5–1 business days","documents":"Chamber of Commerce, covering letter, KSA invitation letter"},
        {"stage":"VFS appointment and biometrics","indicative_sla":"Appointment-dependent","documents":"Consultant attends VFS appointment and biometrics"},
        {"stage":"Visa processing after VFS","indicative_sla":"2 business days","documents":"Subject to embassy/authority"},
        {"stage":"Visa approval and passport dispatch","indicative_sla":"1–2 business days","documents":"Share approved visa with stakeholders and collect travel date"}
      ],
      "note":"Indicative timelines only; actual processing depends on embassy, authority and vendor. Workflow stages are reference data; live vendor/KEBS integrations are not connected."
    })

@app.post("/api/visa/case")
def create_visa_case():
    d=request.get_json(force=True); emp=d.get("employee_id"); country=d.get("country"); typ=d.get("visa_type")
    if not require_employee(emp): return jsonify(error="Employee not found."),404
    if not d.get("kebs_approved") or not d.get("deputation_signed"):
        return jsonify(error="Visa processing is blocked: KEBS VTMS approval and signed deputation are both mandatory."),403
    case="VISA-"+secrets.token_hex(4).upper()
    con=db(); con.execute("INSERT INTO visa_cases VALUES(?,?,?,?,?,?,?,?)",(case,emp,country,typ,1,1,"Degree attestation","Initiated",now_iso())); con.commit(); con.close()
    audit("VISA_CASE_CREATED",emp,case+" "+country+" "+typ)
    return jsonify(case_id=case,status="Initiated",current_stage="Degree attestation",message="Demo visa case created after mandatory KEBS approval and deputation confirmation.")

@app.get("/api/health")
def health(): return jsonify(status="ok",mode="DEMO" if DEMO_MODE else "PRODUCTION",database=str(DB_PATH.name))

init_db()
if __name__=="__main__":
    app.run(host="127.0.0.1",port=int(os.environ.get("PORT","5000")),debug=False)
