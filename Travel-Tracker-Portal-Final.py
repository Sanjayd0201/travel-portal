
# ASCEND - Travel Request Portal - REDESIGNED - Demo page style
# Features: People Excel/CSV Upload, Role-based views, Report Download (CSV), Agency AVIS + Bala
# Tabs via links (?tab=) - NO JS braces, so no SyntaxError. Run: python Travel-Tracker-Portal-Final.py
import json, os, time, re, urllib.parse, csv, io
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import parse_qs, urlparse

def load_json(fn, default):
    if not os.path.exists(fn):
        with open(fn, "w") as f: json.dump(default, f, indent=2)
        return list(default)
    try:
        with open(fn) as f: return json.load(f)
    except: return list(default)
def save_json(fn, data):
    with open(fn, "w") as f: json.dump(data, f, indent=2)

AGENCY_DEFAULT = [{"name":"AVIS","service":"Cab","email":"","phone":"","contact":"","notes":"Cab / Car Rental Only"},{"name":"Bala Travels","service":"Flight + Hotel","email":"","phone":"","contact":"","notes":"Flight + Hotel bookings"}]
EMP_DEFAULT = [{"name":"Priya Sharma","emp_code":"EMP001","dept":"Sales","role":"Requestor","email":"","phone":""},{"name":"Arun Kumar","emp_code":"EMP002","dept":"Operations","role":"Requestor","email":"","phone":""},{"name":"Rajesh","emp_code":"HOD001","dept":"Sales","role":"Approver","email":"","phone":""},{"name":"Meena","emp_code":"HOD002","dept":"Operations","role":"Approver","email":"","phone":""},{"name":"Suresh","emp_code":"MGR001","dept":"HR","role":"Senior Approver","email":"","phone":""}]
REQ_DEFAULT = [
 {"id":1,"name":"Priya Sharma","dept":"Sales","hod":"Rajesh - Sales","type":"Cab","from_city":"Chennai","to_city":"Chennai Airport","date":"2026-12-12","return_date":"","time":"08:00","pickup":"Office, Chennai","drop":"Chennai Airport","pax":1,"purpose":"Airport drop for client visit","status":"Pending HOD Approval","ref":"","agency":"AVIS"},
 {"id":2,"name":"Arun Kumar","dept":"Operations","hod":"Meena - Operations","type":"Flight + Hotel","from_city":"Chennai","to_city":"Bengaluru","date":"2026-12-15","return_date":"2026-12-16","time":"07:00","pickup":"Home","drop":"Hotel, Bengaluru","pax":1,"purpose":"Client meeting","status":"Pending HOD Approval","ref":"","agency":"Bala Travels"},
]
def hods_from(emps):
    out=[]
    for e in emps:
        if e.get("role") in ("Approver","Both","Senior Approver"):
            out.append({"name":e["name"],"dept":e.get("dept",""),"email":e.get("email",""),"phone":e.get("phone",""),"role":e.get("role","")})
    return out
def avis_msg(r):
    return "Hi AVIS Team, Approved cab booking. Employee: "+str(r.get("name",""))+" ("+str(r.get("dept",""))+") | Date: "+str(r.get("date",""))+" | Pickup: "+str(r.get("pickup",""))+" -> Drop: "+str(r.get("drop",""))+" | Time: "+str(r.get("time",""))+" | Purpose: "+str(r.get("purpose",""))+" Please confirm. Thanks!"

CSS = """
*{box-sizing:border-box}body{margin:0;font-family:Inter,system-ui,Arial;background:#eef2f7;color:#0f172a}
header{background:linear-gradient(90deg,#0b2a4a,#0e4a7a);color:#fff;padding:16px 0}
header .in{max-width:1180px;margin:auto;padding:0 16px;display:flex;gap:14px;align-items:center}
header img{height:52px;background:#fff;border-radius:8px;padding:4px}
header h1{margin:0;font-size:22px}header p{margin:4px 0 0;opacity:.85;font-size:13px}
.wrap{max-width:1180px;margin:auto;padding:16px}
.tabs{display:flex;gap:8px;flex-wrap:wrap;margin:14px 0}
.tabs a{border:1px solid #cbd5e1;background:#fff;padding:10px 16px;border-radius:999px;font-weight:800;color:#0f172a;text-decoration:none;font-size:13px}
.tabs a.active{background:#0e4a7a;color:#fff;border-color:#0e4a7a}
.stats{display:grid;grid-template-columns:repeat(6,1fr);gap:10px}
@media(max-width:800px){.stats{grid-template-columns:repeat(3,1fr)}}
.card{background:#fff;border:1px solid #e2e8f0;border-radius:14px;padding:16px;box-shadow:0 2px 10px rgba(15,23,42,.05)}
.grid{display:grid;grid-template-columns:380px 1fr;gap:14px;margin-top:14px}
@media(max-width:900px){.grid{grid-template-columns:1fr}}
label{font-size:13px;font-weight:700}input,select,textarea{width:100%;padding:10px;border:1px solid #cbd5e1;border-radius:10px;margin:5px 0 10px;background:#f8fafc}
button{border:0;border-radius:10px;padding:10px 14px;cursor:pointer;font-weight:800}
.primary{background:#2563eb;color:#fff;width:100%}.green{background:#16a34a;color:#fff}.red{background:#fee2e2;color:#b91c1c}.grey{background:#eef2f7}.blue{background:#dbeafe;color:#1d4ed8}
.badge{display:inline-block;padding:4px 9px;border-radius:999px;background:#e0e7ff;font-size:12px;font-weight:800}
.muted{color:#64748b;font-size:13px;line-height:1.5}.row{margin-top:10px;display:flex;gap:8px;flex-wrap:wrap}.req{margin-bottom:10px}
table{width:100%;border-collapse:collapse;font-size:13px}td,th{border-bottom:1px solid #eee;padding:8px;text-align:left}.small{padding:5px 8px;font-size:12px}
.wa{background:#25D366;color:#fff;padding:9px 12px;border-radius:8px;text-decoration:none;font-weight:800;font-size:13px}
.mail{background:#2563eb;color:#fff;padding:9px 12px;border-radius:8px;text-decoration:none;font-weight:800;font-size:13px}
.notice{background:#fff7ed;border:1px solid #fed7aa;padding:12px;border-radius:12px;font-size:13px}
"""

def tab_link(tab, cur, label):
    cls = "active" if tab==cur else ""
    return '<a class="'+cls+'" href="/?tab='+tab+'">'+label+'</a>'

def render(reqs, emps, q="", tab="request", who="", f_month="", f_dept="", f_type="", f_status="", f_agency=""):
    hods = hods_from(emps)
    def cnt(s):
        if s=="Pending": return sum(1 for r in reqs if r["status"] in ("Pending HOD Approval","Pending Travel Desk Approval"))
        return sum(1 for r in reqs if r["status"]==s)
    # Who am I - role based
    who_obj = next((e for e in emps if e["name"]==who), None)
    who_role = who_obj.get("role","") if who_obj else ""
    who_dept = who_obj.get("dept","") if who_obj else ""
    emp_opts = "".join(['<option value="'+e["name"]+'|'+e.get("dept","")+'">'+e["name"]+' - '+e.get("dept","")+' ('+e.get("role","")+')</option>' for e in emps])
    hod_opts = "".join(['<option>'+h["name"]+' - '+h["dept"]+'</option>' for h in hods])
    who_opts = '<option value="">-- I am Travel Desk (see all) --</option>' + "".join(['<option value="'+e["name"]+'"'+(' selected' if e["name"]==who else '')+'>'+e["name"]+' - '+e.get("role","")+' - '+e.get("dept","")+'</option>' for e in emps])
    # Filter requests by role
    visible = reqs
    if who_obj:
        if who_role=="Requestor": visible = [r for r in reqs if r["name"]==who]
        elif who_role=="Approver": visible = [r for r in reqs if who in r.get("hod","") and r["status"] in ("Pending HOD Approval","Pending Travel Desk Approval","Forwarded to AVIS","Approved - Book by Me","Booked","Completed","Rejected")]
        elif who_role=="Senior Approver": visible = [r for r in reqs if r["name"] in [e["name"] for e in emps if e.get("role") in ("Approver","Both")]]
    visible = [r for r in visible if q.lower() in r["name"].lower()]
    # Report filters
    rep = reqs
    if f_month: rep = [r for r in rep if r.get("date","").startswith(f_month)]
    if f_dept: rep = [r for r in rep if r.get("dept","")==f_dept]
    if f_type: rep = [r for r in rep if r.get("type","")==f_type]
    if f_status: rep = [r for r in rep if r.get("status","")==f_status]
    if f_agency: rep = [r for r in rep if r.get("agency","")==f_agency]
    dept_opts = "".join(['<option value="'+d+'"'+(' selected' if d==f_dept else '')+'>'+d+'</option>' for d in sorted(set(e.get("dept","") for e in emps if e.get("dept")))])
    cards=""
    for r in visible:
        hod_obj = next((h for h in hods if h["name"] in r.get("hod","")), {})
        btn=""
        if r["status"]=="Pending HOD Approval":
            btn='<div class="muted">Step 1: HOD Approval - '+r.get("hod","")+'</div><div class="row"><form method="post" action="/approve_hod" style="display:inline"><input type="hidden" name="id" value="'+str(r["id"])+'"><button class="green">HOD Approve</button></form><form method="post" action="/reject" style="display:inline"><input type="hidden" name="id" value="'+str(r["id"])+'"><button class="red">HOD Reject</button></form></div>'
        elif r["status"]=="Pending Travel Desk Approval":
            btn='<div class="muted">Step 2: Travel Desk Approval - HOD Approved by '+r.get("hod","")+'</div><div class="row"><form method="post" action="/approve" style="display:inline"><input type="hidden" name="id" value="'+str(r["id"])+'"><button class="green">Travel Desk Approve</button></form><form method="post" action="/reject" style="display:inline"><input type="hidden" name="id" value="'+str(r["id"])+'"><button class="red">Travel Desk Reject</button></form></div>'
        elif r["status"]=="Forwarded to AVIS":
            btn='<div class="muted">Forwarded to AVIS - Cab</div><div class="row"><form method="post" action="/complete" style="display:inline"><input type="hidden" name="id" value="'+str(r["id"])+'"><button class="grey">Mark as Completed</button></form></div><p class="muted">'+avis_msg(r)+'</p>'
        elif r["status"]=="Approved - Book by Me":
            btn='<form method="post" action="/book"><input type="hidden" name="id" value="'+str(r["id"])+'"><input name="ref" placeholder="Enter PNR / Hotel Confirmation" required><button class="green">Mark as Booked</button></form>'
        elif r["status"]=="Booked":
            btn='<form method="post" action="/complete"><input type="hidden" name="id" value="'+str(r["id"])+'"><button class="grey">Mark as Completed</button></form>'
        cards += '<div class="card req"><span class="badge">'+r.get("status","")+'</span> <span class="badge">'+r.get("type","")+'</span> <span class="badge">'+r.get("agency","")+'</span><h3>'+r.get("name","")+' - '+r.get("dept","")+'</h3><div class="muted"><b>'+r.get("from_city","")+' - '+r.get("to_city","")+'</b><br>Date: '+r.get("date","")+' | Time: '+r.get("time","")+' | Pax: '+str(r.get("pax",""))+'<br>Pickup: '+r.get("pickup","")+'<br>Drop: '+r.get("drop","")+'<br>Purpose: '+r.get("purpose","")+'<br>HOD: '+r.get("hod","")+'<br>'+('<b>Booking Ref: '+r.get("ref","")+'</b>' if r.get("ref") else '')+'</div>'+btn+'</div>'
    emp_rows="".join(['<tr><td>'+e["name"]+'</td><td>'+e.get("emp_code","")+'</td><td>'+e.get("dept","")+'</td><td>'+e.get("role","")+'</td><td>'+e.get("email","")+'<br>'+e.get("phone","")+'</td><td><form method="post" action="/del_emp"><input type="hidden" name="name" value="'+e["name"]+'"><button class="red small">Remove</button></form></td></tr>' for e in emps])
    rep_rows="".join(['<tr><td>'+r.get("date","")+'</td><td>'+r.get("name","")+'</td><td>'+r.get("dept","")+'</td><td>'+r.get("type","")+'</td><td>'+r.get("from_city","")+' - '+r.get("to_city","")+'</td><td>'+r.get("status","")+'</td><td>'+r.get("agency","")+'</td><td>'+r.get("ref","")+'</td></tr>' for r in rep])
    # Build panels as plain strings - no f-string for HTML
    tabs_html = tab_link("request",tab,"New Request") + tab_link("approvals",tab,"Requests / Approvals") + tab_link("people",tab,"People + Excel Upload") + tab_link("reports",tab,"Reports") + tab_link("agency",tab,"Agency Contacts")
    who_bar = '<div class="card"><form method="get"><label>I am (choose your name - shows only your role view):</label><select name="who" onchange="this.form.submit()">'+who_opts+'</select><input type="hidden" name="tab" value="'+tab+'"><p class="muted">Travel Desk: leave as Travel Desk to see all. Requestor sees only own requests. Approver sees only own dept approvals. Senior Approver sees HOD travel. No password - name selection only.</p></form></div>'
    request_panel = '<div class="grid"><div class="card"><h2>New Travel Request</h2><form method="post" action="/add"><label>Employee Name</label><select name="emp">'+emp_opts+'</select><label>Department HOD - Approver</label><select name="hod">'+hod_opts+'</select><label>Travel Type</label><select name="type"><option>Cab</option><option>Flight</option><option>Hotel</option><option>Flight + Hotel</option><option>Cab + Flight + Hotel</option></select><label>From City</label><input name="from_city" placeholder="Chennai"><label>To City</label><input name="to_city" placeholder="Bengaluru"><label>Travel Date</label><input name="date" type="date"><label>Return Date</label><input name="return_date" type="date"><label>Pickup Time</label><input name="time" type="time"><label>Pickup Location</label><input name="pickup" placeholder="Office / Home"><label>Drop Location</label><input name="drop" placeholder="Airport / Hotel"><label>Passengers</label><input name="pax" type="number" value="1"><label>Purpose</label><textarea name="purpose" placeholder="Client meeting..."></textarea><button class="primary">Submit Request</button></form></div><div><div class="card"><h2>Requests</h2><form method="get"><input type="hidden" name="tab" value="request"><input type="hidden" name="who" value="'+who+'"><input name="q" value="'+q+'" placeholder="Search by employee name..."><button>Search</button></form><br>'+(cards or '<p>No requests</p>')+'</div></div></div>'
    approvals_panel = '<div class="card"><h2>Requests / Approvals</h2><form method="get"><input type="hidden" name="tab" value="approvals"><input type="hidden" name="who" value="'+who+'"><input name="q" value="'+q+'" placeholder="Search by employee name..."><button>Search</button></form><br>'+(cards or '<p>No requests</p>')+'</div>'
    people_panel = '<div class="card"><h2>People List + Excel Upload - Travel Desk Only</h2><p class="muted">Excel format: Name | Emp Code | Department | Role | Email | WhatsApp Number. Role must be Requestor / Approver / Both / Senior Approver. Steps: 1) Download Template 2) Fill in Excel 3) Save As CSV 4) Upload CSV here.</p><div class="row"><a class="mail" href="/template.csv">Download Template CSV</a></div><br><form method="post" action="/upload_csv" enctype="multipart/form-data"><label>Upload CSV file (from Excel Save As CSV)</label><input type="file" name="file" accept=".csv" required><button class="primary">Upload People CSV - Replaces List</button></form><p class="muted">Upload replaces the full People List. Keep a copy of your Excel.</p><br><h3>Add One Person</h3><form method="post" action="/add_emp"><input name="name" placeholder="Name" required><input name="emp_code" placeholder="Emp Code - e.g. EMP001"><input name="dept" placeholder="Department" required><input name="email" placeholder="Email"><input name="phone" placeholder="WhatsApp - 9876543210"><select name="role"><option>Requestor</option><option>Approver</option><option>Both</option><option>Senior Approver</option></select><button class="primary">Add Person</button></form><br><table><tr><th>Name</th><th>Emp Code</th><th>Dept</th><th>Role</th><th>Contact</th><th></th></tr>'+emp_rows+'</table></div>'
    report_qs = "month="+urllib.parse.quote(f_month)+"&dept="+urllib.parse.quote(f_dept)+"&type="+urllib.parse.quote(f_type)+"&status="+urllib.parse.quote(f_status)+"&agency="+urllib.parse.quote(f_agency)
    reports_panel = '<div class="card"><h2>Reports - Travel Desk</h2><form method="get"><input type="hidden" name="tab" value="reports"><label>Month (YYYY-MM, e.g. 2026-12 - leave blank for all)</label><input name="month" value="'+f_month+'" placeholder="2026-12"><label>Department</label><select name="dept"><option value="">All Departments</option>'+dept_opts+'</select><label>Travel Type</label><select name="type"><option value="">All Types</option><option'+(' selected' if f_type=="Cab" else '')+'>Cab</option><option'+(' selected' if f_type=="Flight" else '')+'>Flight</option><option'+(' selected' if f_type=="Hotel" else '')+'>Hotel</option><option'+(' selected' if f_type=="Flight + Hotel" else '')+'>Flight + Hotel</option><option'+(' selected' if f_type=="Cab + Flight + Hotel" else '')+'>Cab + Flight + Hotel</option></select><label>Status</label><select name="status"><option value="">All Status</option><option'+(' selected' if f_status=="Pending HOD Approval" else '')+'>Pending HOD Approval</option><option'+(' selected' if f_status=="Pending Travel Desk Approval" else '')+'>Pending Travel Desk Approval</option><option'+(' selected' if f_status=="Forwarded to AVIS" else '')+'>Forwarded to AVIS</option><option'+(' selected' if f_status=="Approved - Book by Me" else '')+'>Approved - Book by Me</option><option'+(' selected' if f_status=="Booked" else '')+'>Booked</option><option'+(' selected' if f_status=="Completed" else '')+'>Completed</option><option'+(' selected' if f_status=="Rejected" else '')+'>Rejected</option></select><label>Agency</label><select name="agency"><option value="">All Agencies</option><option'+(' selected' if f_agency=="AVIS" else '')+'>AVIS</option><option'+(' selected' if f_agency=="Bala Travels" else '')+'>Bala Travels</option></select><button class="primary">Show Report</button></form><br><div class="row"><a class="mail" href="/report.csv?'+report_qs+'">Download Report Excel (CSV)</a></div><p class="muted">Showing '+str(len(rep))+' requests with current filters. CSV opens in Excel.</p><table><tr><th>Date</th><th>Employee</th><th>Dept</th><th>Type</th><th>Route</th><th>Status</th><th>Agency</th><th>Ref</th></tr>'+(rep_rows or '<tr><td colspan="8">No data for filters</td></tr>')+'</table></div>'
    agency_panel = '<div class="card"><h2>Agency Contacts - AVIS + Bala Travels</h2><table><tr><th>Agency</th><th>Service</th><th>Email</th><th>WhatsApp</th><th>Notes</th></tr><tr><td>AVIS</td><td>Cab</td><td>Fill in People / Manage</td><td>Fill in People / Manage</td><td>Cab / Car Rental Only</td></tr><tr><td>Bala Travels</td><td>Flight + Hotel</td><td>Fill in People / Manage</td><td>Fill in People / Manage</td><td>Flight + Hotel bookings</td></tr></table><p class="muted">Cab requests after Travel Desk approval go to AVIS. Flight + Hotel requests are booked by Travel Desk via Bala Travels.</p></div>'
    body = ""
    if tab=="request": body = request_panel
    elif tab=="approvals": body = approvals_panel
    elif tab=="people": body = people_panel
    elif tab=="reports": body = reports_panel
    elif tab=="agency": body = agency_panel
    else: body = request_panel
    html = "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>Ascend - Travel Request Portal</title><style>"+CSS+"</style></head><body><header><div class=\"in\"><img src=\"/logo.png\" onerror=\"this.style.display='none'\"><div><h1>Ascend Performance Materials India Pvt Ltd</h1><p>Travel Request Portal - Request - HOD Approval - Travel Desk - AVIS / Bala Travels</p></div></div></header><div class=\"wrap\"><div class=\"tabs\">"+tabs_html+"</div>"+who_bar+"<div class=\"stats\" style=\"margin-top:14px\"><div class=\"card\"><b>"+str(len(reqs))+"</b><br>Total</div><div class=\"card\"><b>"+str(cnt("Pending"))+"</b><br>Pending</div><div class=\"card\"><b>"+str(cnt("Forwarded to AVIS"))+"</b><br>Forwarded to AVIS</div><div class=\"card\"><b>"+str(cnt("Approved - Book by Me"))+"</b><br>Book by Me</div><div class=\"card\"><b>"+str(cnt("Booked"))+"</b><br>Booked</div><div class=\"card\"><b>"+str(cnt("Completed"))+"</b><br>Completed</div></div><div style=\"margin-top:14px\">"+body+"</div></div></body></html>"
    return html

def parse_csv_text(text):
    rows=[]
    reader = csv.DictReader(io.StringIO(text))
    for r in reader:
        # Normalize keys
        def g(*keys):
            for k in keys:
                if k in r and r[k]: return str(r[k]).strip()
            # case-insensitive
            for kk,v in r.items():
                if kk and kk.strip().lower() in [x.lower() for x in keys]: return str(v).strip()
            return ""
        name = g("Name")
        if not name: continue
        rows.append({"name":name,"emp_code":g("Emp Code","EmpCode","Emp_Code"),"dept":g("Department","Dept"),"role":g("Role") or "Requestor","email":g("Email"),"phone":g("WhatsApp Number","WhatsApp","Phone")})
    return rows

class H(BaseHTTPRequestHandler):
    def do_GET(self):
        parsed = urlparse(self.path); qs = parse_qs(parsed.query)
        def qv(k): return qs.get(k,[""])[0]
        if parsed.path == "/logo.png":
            try:
                with open("ascend_logo.png","rb") as f: data=f.read()
                self.send_response(200); self.send_header("Content-Type","image/png"); self.send_header("Content-Length",str(len(data))); self.end_headers(); self.wfile.write(data); return
            except:
                self.send_response(404); self.end_headers(); return
        if parsed.path == "/template.csv":
            out = "Name,Emp Code,Department,Role,Email,WhatsApp Number\nPriya Sharma,EMP001,Sales,Requestor,priya@ascend.com,9876543210\nRajesh,HOD001,Sales,Approver,rajesh@ascend.com,9876543212\n"
            self.send_response(200); self.send_header("Content-Type","text/csv"); self.send_header("Content-Disposition","attachment; filename=Employee_HOD_List_Template.csv"); self.end_headers(); self.wfile.write(out.encode()); return
        if parsed.path == "/report.csv":
            reqs = load_json("travel_requests.json", REQ_DEFAULT)
            f_month=qv("month"); f_dept=qv("dept"); f_type=qv("type"); f_status=qv("status"); f_agency=qv("agency")
            rep=reqs
            if f_month: rep=[r for r in rep if r.get("date","").startswith(f_month)]
            if f_dept: rep=[r for r in rep if r.get("dept","")==f_dept]
            if f_type: rep=[r for r in rep if r.get("type","")==f_type]
            if f_status: rep=[r for r in rep if r.get("status","")==f_status]
            if f_agency: rep=[r for r in rep if r.get("agency","")==f_agency]
            buf=io.StringIO(); w=csv.writer(buf); w.writerow(["Req ID","Date","Employee","Department","HOD","Travel Type","From","To","Return Date","Purpose","Status","Agency","Booking Ref"])
            for r in rep: w.writerow([r.get("id",""),r.get("date",""),r.get("name",""),r.get("dept",""),r.get("hod",""),r.get("type",""),r.get("from_city",""),r.get("to_city",""),r.get("return_date",""),r.get("purpose",""),r.get("status",""),r.get("agency",""),r.get("ref","")])
            data=buf.getvalue().encode()
            self.send_response(200); self.send_header("Content-Type","text/csv"); self.send_header("Content-Disposition","attachment; filename=Travel_Report.csv"); self.end_headers(); self.wfile.write(data); return
        html = render(load_json("travel_requests.json",REQ_DEFAULT), load_json("employees.json",EMP_DEFAULT), qv("q"), qv("tab") or "request", qv("who"), qv("month"), qv("dept"), qv("type"), qv("status"), qv("agency"))
        self.send_response(200); self.send_header("Content-Type","text/html"); self.end_headers(); self.wfile.write(html.encode())
    def do_POST(self):
        # File upload
        if self.path=="/upload_csv":
            try:
                ln2=int(self.headers.get("Content-Length",0))
                raw=self.rfile.read(ln2)
                ctype=self.headers.get("Content-Type","")
                m=re.search(r"boundary=([^;]+)", ctype)
                text=""
                if m:
                    bnd=m.group(1).strip().strip('"').encode()
                    parts=raw.split(b"--"+bnd)
                    for part in parts:
                        if b"Content-Disposition" in part and b"filename=" in part:
                            # headers end at blank line
                            idx=part.find(b"\r\n\r\n")
                            if idx!=-1:
                                body=part[idx+4:]
                                # strip trailing CRLF before next boundary
                                if body.endswith(b"\r\n"): body=body[:-2]
                                text=body.decode("utf-8-sig", errors="ignore")
                                break
                if text:
                    rows=parse_csv_text(text)
                    if rows: save_json("employees.json", rows)
            except Exception as e:
                print("Upload failed", e)
            self.send_response(303); self.send_header("Location","/?tab=people"); self.end_headers(); return
        ln=int(self.headers.get("Content-Length",0)); data=parse_qs(self.rfile.read(ln).decode())
        def v(k): return data.get(k,[""])[0]
        reqs=load_json("travel_requests.json",REQ_DEFAULT); emps=load_json("employees.json",EMP_DEFAULT)
        if self.path=="/add":
            emp=v("emp").split("|"); new_r={"id":int(time.time()*1000),"name":emp[0],"dept":emp[1] if len(emp)>1 else "","hod":v("hod"),"type":v("type"),"from_city":v("from_city"),"to_city":v("to_city"),"date":v("date"),"return_date":v("return_date"),"time":v("time"),"pickup":v("pickup"),"drop":v("drop"),"pax":v("pax") or 1,"purpose":v("purpose"),"status":"Pending HOD Approval","ref":"","agency":"AVIS" if v("type")=="Cab" else "Bala Travels"}
            reqs.insert(0,new_r)
        elif self.path=="/add_emp": emps.append({"name":v("name"),"emp_code":v("emp_code"),"dept":v("dept"),"role":v("role") or "Requestor","email":v("email"),"phone":v("phone")})
        elif self.path=="/del_emp": emps=[e for e in emps if e["name"]!=v("name")]
        else:
            rid=int(v("id") or 0)
            for r in reqs:
                if r["id"]==rid:
                    if self.path=="/approve_hod": r["status"]="Pending Travel Desk Approval"
                    elif self.path=="/approve": r["status"]="Forwarded to AVIS" if r["type"]=="Cab" else "Approved - Book by Me"
                    elif self.path=="/reject": r["status"]="Rejected"
                    elif self.path=="/book": r["status"]="Booked"; r["ref"]=v("ref")
                    elif self.path=="/complete": r["status"]="Completed"
        save_json("travel_requests.json",reqs); save_json("employees.json",emps)
        self.send_response(303); self.send_header("Location","/"); self.end_headers()
    def log_message(self,*a): pass

if __name__=="__main__":
    print("Ascend Travel Portal running - http://127.0.0.1:5000")
    HTTPServer(("0.0.0.0",5000),H).serve_forever()
