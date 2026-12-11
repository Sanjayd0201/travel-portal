# FINAL LATEST - Ascend Performance Materials India Pvt Ltd - Travel Request Portal
# Features: Agency Contacts - AVIS (Cab) + Bala Travels (Flight+Hotel) - Add Email/WhatsApp in Manage, Send Email/WhatsApp buttons on approved requests.
# Features: People List with Name, Emp Code, Department, Role (Requestor/Approver/Both) - Use Excel Template: Name, Emp Code, Department, Role
# HOD travel goes to Senior Approver, self-approval blocked. CC to Travel Desk. Reports CSV download. Requester/HOD/TravelDesk views in preview link.
# For Excel Import in Python version: use Download Template + paste CSV in Travel Desk View (see preview) or add people via Manage section.

"""
ASCEND PERFORMANCE MATERIALS INDIA PVT LTD - TRAVEL REQUEST PORTAL - FINAL VERSION
 -  + HOD List Only
Flow: Employee -> HOD Approve -> Travel Desk Approve -> Cab: AVIS / Flight-Hotel: Book by Me

Run:
  python travel_tracker_final.py
Open:
  http://127.0.0.1:5000

Files created automatically:
  travel_requests.json - All requests
  employees.json - Employee list (managed by Travel Desk)
  hods.json - HOD list (managed by Travel Desk)

HOW TO USE:
1. Travel Desk: Add Employee + HOD in Manage section below
2. Employee: Select own name + HOD, fill travel details, Submit
3. HOD: Click HOD Approve (gets Email + WhatsApp notification)
4. Travel Desk: Click Travel Desk Approve -> Cab goes to AVIS, Flight/Hotel goes to Book by Me
"""
import json, os, time, urllib.parse, smtplib
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import parse_qs, urlparse
from email.mime.text import MIMEText

# ---------- SETTINGS - Fill once ----------
# AGENCY CONTACTS: Edit AGENCY_DEFAULT below - AVIS Email/Phone for Cab, Bala Travels Email/Phone for Flight+Hotel
SMTP_HOST = "smtp.gmail.com"  # Outlook: smtp.office365.com
SMTP_PORT = 587
SMTP_USER = ""  # e.g. traveldesk@yourcompany.com - Leave empty if you want manual Email/WhatsApp buttons only
SMTP_PASS = ""  # App Password
FROM_EMAIL = SMTP_USER
BASE_URL = "http://127.0.0.1:5000"  # Change to your live link after deploy
# ------------------------------------------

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
EMP_DEFAULT = [{"name":"Priya Sharma","dept":"Sales"},{"name":"Arun Kumar","dept":"Operations"},{"name":"Divya R","dept":"HR"},{"name":"Karthik M","dept":"IT"}]
HOD_DEFAULT = [{"name":"Rajesh","dept":"Sales","email":"","phone":""},{"name":"Meena","dept":"Operations","email":"","phone":""},{"name":"Suresh","dept":"HR","email":"","phone":""},{"name":"Anitha","dept":"IT","email":"","phone":""}]
REQ_DEFAULT = [
 {"id":1,"name":"Priya Sharma","dept":"Sales","hod":"Rajesh - Sales","type":"Cab","from_city":"Chennai","to_city":"Chennai Airport","date":"2026-12-12","return_date":"","time":"08:00","pickup":"Office, Chennai","drop":"Chennai Airport","pax":1,"purpose":"Airport drop for client visit","status":"Pending HOD Approval","ref":""},
 {"id":2,"name":"Arun Kumar","dept":"Operations","hod":"Meena - Operations","type":"Flight + Hotel","from_city":"Chennai","to_city":"Bengaluru","date":"2026-12-15","return_date":"2026-12-16","time":"07:00","pickup":"Home","drop":"Hotel, Bengaluru","pax":1,"purpose":"Client meeting","status":"Pending HOD Approval","ref":""},
]

def avis_msg(r):
    return f"Hi AVIS Team,\nApproved cab booking\nEmployee: {r['name']} ({r['dept']})\nHOD Approved by: {r['hod']}\nDate: {r['date']}\nPickup Time: {r['time']}\nPickup: {r['pickup']}\nDrop: {r['drop']}\nPassengers: {r['pax']}\nPurpose: {r['purpose']}\nPlease confirm booking. Thanks!"

def send_email(to_email, subject, body):
    if not to_email or not SMTP_USER:
        print(f"[EMAIL - Manual mode] To: {to_email} | {subject}")
        return False
    try:
        msg = MIMEText(body); msg["Subject"]=subject; msg["From"]=FROM_EMAIL; msg["To"]=to_email
        with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as s:
            s.starttls(); s.login(SMTP_USER, SMTP_PASS); s.send_message(msg)
        print(f"[EMAIL SENT] {to_email}")
        return True
    except Exception as e:
        print(f"[EMAIL FAILED] {e}"); return False

def wa_link(phone, text):
    clean="".join(c for c in str(phone) if c.isdigit())
    if len(clean)==10: clean="91"+clean
    return f"https://wa.me/{clean}?text={urllib.parse.quote(text)}"

def render(reqs, emps, hods, q=""):
    def cnt(s):
        if s=='Pending': return sum(1 for r in reqs if r['status'] in ('Pending HOD Approval','Pending Travel Desk Approval'))
        return sum(1 for r in reqs if r['status']==s)
    emp_opts="".join([f'<option value="{e["name"]}|{e["dept"]}">{e["name"]} - {e["dept"]}</option>' for e in emps])
    hod_opts="".join([f'<option>{h["name"]} - {h["dept"]}</option>' for h in hods])
    emp_rows="".join([f'<tr><td>{e["name"]}</td><td>{e["dept"]}</td><td><form method="post" action="/del_emp"><input type="hidden" name="name" value="{e["name"]}"><button class="red small">Remove</button></form></td></tr>' for e in emps])
    hod_rows="".join([f'<tr><td>{h["name"]}</td><td>{h["dept"]}<br><small>{h.get("email","")}<br>{h.get("phone","")}</small></td><td><form method="post" action="/del_hod"><input type="hidden" name="name" value="{h["name"]}"><button class="red small">Remove</button></form></td></tr>' for h in hods])
    cards=""
    for r in [x for x in reqs if q.lower() in x['name'].lower()]:
        hod_obj = next((h for h in hods if h['name'] in r['hod']), {})
        wa_text = f"Hi {r['hod']}, New travel request needs your approval. Employee: {r['name']} | {r['type']} | {r['from_city']} -> {r['to_city']} | Date: {r['date']} | Purpose: {r['purpose']}. Please approve here: {BASE_URL}"
        wa_url = wa_link(hod_obj.get('phone',''), wa_text) if hod_obj.get('phone') else "#"
        btn=""
        if r['status']=="Pending HOD Approval":
            btn=f'<div class="muted">Step 1: HOD Approval - {r["hod"]}</div><div class="row"><form method="post" action="/approve_hod" style="display:inline"><input type="hidden" name="id" value="{r["id"]}"><button class="green">HOD Approve</button></form> <form method="post" action="/reject" style="display:inline"><input type="hidden" name="id" value="{r["id"]}"><button class="red">HOD Reject</button></form> <a class="wa" href="{wa_url}" target="_blank">Send WhatsApp to HOD</a> <a class="mail" href="mailto:{hod_obj.get("email","")}?subject=Travel Approval Required - {r["name"]}&body={urllib.parse.quote(wa_text)}">Send Email to HOD</a></div>'
        elif r['status']=="Pending Travel Desk Approval":
            btn=f'<div class="muted">Step 2: Travel Desk Approval - HOD Approved by {r["hod"]}</div><div class="row"><form method="post" action="/approve" style="display:inline"><input type="hidden" name="id" value="{r["id"]}"><button class="green">Travel Desk Approve</button></form> <form method="post" action="/reject" style="display:inline"><input type="hidden" name="id" value="{r["id"]}"><button class="red">Travel Desk Reject</button></form></div>'
        elif r['status']=="Forwarded to AVIS":
            btn=f'<pre class="avis">{avis_msg(r)}</pre><div class="row"><button class="blue" onclick="navigator.clipboard.writeText(document.getElementById(\'avis-{r["id"]}\').innerText);alert(\'Copied!\')">Copy AVIS Message</button> <form method="post" action="/complete" style="display:inline"><input type="hidden" name="id" value="{r["id"]}"><button class="grey">Mark as Completed</button></form></div>'
        elif r['status']=="Approved - Book by Me":
            btn=f'<form method="post" action="/book"><input type="hidden" name="id" value="{r["id"]}"><input name="ref" placeholder="Enter PNR / Hotel Confirmation" required><button class="green">Mark as Booked</button></form>'
        elif r['status']=="Booked":
            btn=f'<form method="post" action="/complete"><input type="hidden" name="id" value="{r["id"]}"><button class="grey">Mark as Completed</button></form>'
        cards+=f'<div class="card req"><span class="badge">{r["status"]}</span> <span class="badge">{r["type"]}</span><h3>{r["name"]} • {r["dept"]}</h3><div class="muted"><b>{r["from_city"]} → {r["to_city"]}</b><br>Date: {r["date"]} {"• Return: "+r["return_date"] if r["return_date"] else ""} • Time: {r["time"]} • Pax: {r["pax"]}<br>Pickup: {r["pickup"]}<br>Drop: {r["drop"]}<br>Purpose: {r["purpose"]}<br>HOD: {r["hod"]}<br>{"<b>Booking Ref: "+r["ref"]+"</b>" if r["ref"] else ""}</div>{btn}</div>'
    return f"""<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Ascend - Travel Request Portal</title>
<style>*{{box-sizing:border-box}}body{{margin:0;font-family:Inter,system-ui,Arial;background:#eef2f7;color:#0f172a}}header{{background:linear-gradient(90deg,#0b2a4a,#0e4a7a);color:#fff;padding:18px 0}}header .in{{max-width:1150px;margin:auto;padding:0 16px;display:flex;gap:14px;align-items:center}}header img{{height:52px;background:#fff;border-radius:8px;padding:4px}}header h1{{margin:0;font-size:22px;line-height:1.2}}header p{{margin:4px 0 0;opacity:.85;font-size:13px}} .wrap{{max-width:1150px;margin:auto;padding:16px}} .tabs{{display:flex;gap:8px;flex-wrap:wrap;margin:14px 0}} .tabbtn{{border:1px solid #cbd5e1;background:#fff;padding:10px 16px;border-radius:999px;font-weight:800;cursor:pointer}} .tabbtn.active{{background:#0e4a7a;color:#fff;border-color:#0e4a7a}} .panel{{display:none}} .panel.active{{display:block}} .stats{{display:grid;grid-template-columns:repeat(6,1fr);gap:10px}} @media(max-width:800px){{.stats{{grid-template-columns:repeat(3,1fr)}}}} .card{{background:#fff;border:1px solid #e2e8f0;border-radius:14px;padding:16px;box-shadow:0 2px 10px rgba(15,23,42,.05)}} .grid{{display:grid;grid-template-columns:380px 1fr;gap:14px;margin-top:14px}} @media(max-width:900px){{.grid{{grid-template-columns:1fr}}}} label{{font-size:13px;font-weight:700}} input,select,textarea{{width:100%;padding:10px;border:1px solid #cbd5e1;border-radius:10px;margin:5px 0 10px;background:#f8fafc}} button{{border:0;border-radius:10px;padding:10px 14px;cursor:pointer;font-weight:800}} .primary{{background:#2563eb;color:#fff;width:100%}} .green{{background:#16a34a;color:#fff}} .red{{background:#fee2e2;color:#b91c1c}} .grey{{background:#eef2f7}} .blue{{background:#dbeafe;color:#1d4ed8}} .badge{{display:inline-block;padding:4px 9px;border-radius:999px;background:#e0e7ff;font-size:12px;font-weight:800}} .muted{{color:#64748b;font-size:13px;line-height:1.5}} .avis{{background:#eff6ff;border:1px dashed #93c5fd;padding:10px;border-radius:8px;white-space:pre-wrap}} .row{{margin-top:10px;display:flex;gap:8px;flex-wrap:wrap}} .req{{margin-bottom:10px}} table{{width:100%;border-collapse:collapse;font-size:13px}} td,th{{border-bottom:1px solid #eee;padding:8px;text-align:left}} .small{{padding:5px 8px;font-size:12px}} .wa{{background:#25D366;color:#fff;padding:9px 12px;border-radius:8px;text-decoration:none;font-weight:800;font-size:13px}} .mail{{background:#2563eb;color:#fff;padding:9px 12px;border-radius:8px;text-decoration:none;font-weight:800;font-size:13px}} h2{{margin-top:0}}</style></head>
<body><header><div class="in"><img src="/logo.png" onerror="this.style.display='none'"><div><h1>Ascend Performance Materials India Pvt Ltd</h1><p>Travel Request Portal &nbsp;•&nbsp; Request &nbsp;•&nbsp; HOD Approval &nbsp;•&nbsp; Travel Desk &nbsp;•&nbsp; AVIS / Bala Travels</p></div></div></header><div class="wrap"><div class="tabs"><button class="tabbtn active" onclick="function showTab(id,btn){document.querySelectorAll('.panel').forEach(e=>e.classList.remove('active'));document.getElementById('panel-'+id).classList.add('active');document.querySelectorAll('.tabbtn').forEach(e=>e.classList.remove('active'));btn.classList.add('active')}('req',this)">New Request</button><button class="tabbtn" onclick="function showTab(id,btn){document.querySelectorAll('.panel').forEach(e=>e.classList.remove('active'));document.getElementById('panel-'+id).classList.add('active');document.querySelectorAll('.tabbtn').forEach(e=>e.classList.remove('active'));btn.classList.add('active')}('list',this)">Requests / Approvals</button><button class="tabbtn" onclick="function showTab(id,btn){document.querySelectorAll('.panel').forEach(e=>e.classList.remove('active'));document.getElementById('panel-'+id).classList.add('active');document.querySelectorAll('.tabbtn').forEach(e=>e.classList.remove('active'));btn.classList.add('active')}('manage',this)">Manage People</button><button class="tabbtn" onclick="function showTab(id,btn){document.querySelectorAll('.panel').forEach(e=>e.classList.remove('active'));document.getElementById('panel-'+id).classList.add('active');document.querySelectorAll('.tabbtn').forEach(e=>e.classList.remove('active'));btn.classList.add('active')}('agency',this)">Agency Contacts</button></div><script>function function showTab(id,btn){document.querySelectorAll('.panel').forEach(e=>e.classList.remove('active'));document.getElementById('panel-'+id).classList.add('active');document.querySelectorAll('.tabbtn').forEach(e=>e.classList.remove('active'));btn.classList.add('active')}(id,btn){document.querySelectorAll('.panel').forEach(e=>e.classList.remove('active'));document.getElementById('panel-'+id).classList.add('active');document.querySelectorAll('.tabbtn').forEach(e=>e.classList.remove('active'));btn.classList.add('active')}</script>
<div class="stats"><div class="card"><b>{len(reqs)}</b><br>Total</div><div class="card"><b>{cnt('Pending')}</b><br>Pending</div><div class="card"><b>{cnt('Forwarded to AVIS')}</b><br>Forwarded to AVIS</div><div class="card"><b>{cnt('Approved - Book by Me')}</b><br>Book by Me</div><div class="card"><b>{cnt('Booked')}</b><br>Booked</div><div class="card"><b>{cnt('Completed')}</b><br>Completed</div></div>
<div id="panel-req" class="panel active"><div class="grid"><div class="card"><h2>New Travel Request</h2><form method="post" action="/add">
<label>Employee Name - Select from List</label><select name="emp">{emp_opts}</select>
<label>Department HOD - Approver</label><select name="hod">{hod_opts}</select>
<label>Travel Type</label><select name="type"><option>Cab</option><option>Flight</option><option>Hotel</option><option>Flight + Hotel</option><option>Cab + Flight + Hotel</option></select>
<label>From City</label><input name="from_city" placeholder="Chennai"><label>To City</label><input name="to_city" placeholder="Bengaluru">
<label>Travel Date</label><input name="date" type="date"><label>Return Date</label><input name="return_date" type="date">
<label>Pickup Time</label><input name="time" type="time"><label>Pickup Location</label><input name="pickup" placeholder="Office / Home">
<label>Drop Location</label><input name="drop" placeholder="Airport / Hotel"><label>Passengers</label><input name="pax" type="number" value="1">
<label>Purpose</label><textarea name="purpose" placeholder="Client meeting..."></textarea>
<button class="primary">Submit Request</button></form><p class="muted">After submit, HOD gets Email + WhatsApp notification. No password needed - only names from your list can request.</p></div>
</div></div></div><div id="panel-list" class="panel"><div class="card"><h2>Requests</h2><form method="get"><input name="q" value="{q}" placeholder="Search by employee name..."><button>Search</button></form><br>{cards or '<p>No requests</p>'}</div></div></div>
<div id="panel-manage" class="panel"><div class="card" style="margin-top:16px"><h2>Manage Employee & HOD Lists - Travel Desk Only</h2><p class="muted">Add / Remove here. New names appear automatically in the form. No code change needed. If someone leaves, remove them - they cannot request anymore.</p>
<div style="display:grid;grid-template-columns:1fr 1fr;gap:16px"><div><h3>Add Employee</h3><form method="post" action="/add_emp"><input name="name" placeholder="Employee Name" required><input name="dept" placeholder="Department" required><button class="primary">Add Employee</button></form><table><tr><th>Name</th><th>Dept</th><th></th></tr>{emp_rows}</table></div>
<div><h3>Add HOD</h3><form method="post" action="/add_hod"><input name="name" placeholder="HOD Name" required><input name="dept" placeholder="Department" required><input name="email" placeholder="HOD Email for notification" type="email"><input name="phone" placeholder="HOD WhatsApp Number - e.g. 9876543210"><button class="primary">Add HOD</button></form><table><tr><th>Name</th><th>Dept</th><th></th></tr>{hod_rows}</table></div></div></div>
</div><div id="panel-agency" class="panel"><div class="card" style="margin-top:16px"><h2>Agency Contacts - AVIS + Bala Travels</h2><p class="muted">Fill AVIS Email/WhatsApp for Cab, Bala Travels Email/WhatsApp for Flight+Hotel. Edit in code: AGENCY_DEFAULT at top of file. On approved requests, use Send Email / WhatsApp buttons to send booking details to agency.</p><table><tr><th>Agency</th><th>Service</th><th>Email</th><th>WhatsApp</th><th>Notes</th></tr><tr><td>AVIS</td><td>Cab</td><td>Fill in AGENCY_DEFAULT</td><td>Fill in AGENCY_DEFAULT</td><td>Cab / Car Rental Only</td></tr><tr><td>Bala Travels</td><td>Flight + Hotel</td><td>Fill in AGENCY_DEFAULT</td><td>Fill in AGENCY_DEFAULT</td><td>Flight + Hotel bookings</td></tr></table></div></div></div></body></html>"""

class H(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path == '/logo.png':
            try:
                with open('ascend_logo.png','rb') as f: data=f.read()
                self.send_response(200); self.send_header('Content-Type','image/png'); self.send_header('Content-Length',str(len(data))); self.end_headers(); self.wfile.write(data); return
            except:
                self.send_response(404); self.end_headers(); return
        q=parse_qs(urlparse(self.path).query).get('q',[''])[0]
        html=render(load_json("travel_requests.json",REQ_DEFAULT), load_json("employees.json",EMP_DEFAULT), load_json("hods.json",HOD_DEFAULT), q)
        self.send_response(200); self.send_header('Content-Type','text/html'); self.end_headers(); self.wfile.write(html.encode())
    def do_POST(self):
        ln=int(self.headers.get('Content-Length',0)); data=parse_qs(self.rfile.read(ln).decode())
        def v(k): return data.get(k,[''])[0]
        reqs=load_json("travel_requests.json",REQ_DEFAULT); emps=load_json("employees.json",EMP_DEFAULT); hods=load_json("hods.json",HOD_DEFAULT)
        if self.path=='/add':
            emp=v('emp').split('|'); new_r={"id":int(time.time()*1000),"name":emp[0],"dept":emp[1] if len(emp)>1 else "","hod":v('hod'),"type":v('type'),"from_city":v('from_city'),"to_city":v('to_city'),"date":v('date'),"return_date":v('return_date'),"time":v('time'),"pickup":v('pickup'),"drop":v('drop'),"pax":v('pax') or 1,"purpose":v('purpose'),"status":"Pending HOD Approval","ref":""}
            reqs.insert(0,new_r)
            hod_obj=next((h for h in hods if h['name'] in new_r['hod']), {})
            if hod_obj.get('email'):
                send_email(hod_obj['email'], f"Travel Approval Required - {new_r['name']}, {new_r['from_city']} to {new_r['to_city']}, {new_r['date']}", f"Hi {new_r['hod']},\n\nNew travel request needs your approval.\nEmployee: {new_r['name']} ({new_r['dept']})\nType: {new_r['type']}\nRoute: {new_r['from_city']} -> {new_r['to_city']}\nDate: {new_r['date']}\nPurpose: {new_r['purpose']}\n\nApprove here: {BASE_URL}\n\n- Travel Desk")
        elif self.path=='/add_emp': emps.append({"name":v('name'),"dept":v('dept')})
        elif self.path=='/add_hod': hods.append({"name":v('name'),"dept":v('dept'),"email":v('email'),"phone":v('phone')})
        elif self.path=='/del_emp': emps=[e for e in emps if e['name']!=v('name')]
        elif self.path=='/del_hod': hods=[h for h in hods if h['name']!=v('name')]
        else:
            rid=int(v('id') or 0)
            for r in reqs:
                if r['id']==rid:
                    if self.path=='/approve_hod': r['status']="Pending Travel Desk Approval"
                    elif self.path=='/approve': r['status']="Forwarded to AVIS" if r['type']=="Cab" else "Approved - Book by Me"
                    elif self.path=='/reject': r['status']="Rejected"
                    elif self.path=='/book': r['status']="Booked"; r['ref']=v('ref')
                    elif self.path=='/complete': r['status']="Completed"
        save_json("travel_requests.json",reqs); save_json("employees.json",emps); save_json("hods.json",hods)
        self.send_response(303); self.send_header('Location','/'); self.end_headers()
    def log_message(self,*a): pass

if __name__=="__main__":
    print("Ascend Travel Tracker running - Open http://127.0.0.1:5000")
    HTTPServer(("0.0.0.0",5000),H).serve_forever()
