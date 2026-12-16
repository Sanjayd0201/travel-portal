# Ascend Travel Portal - ENGLISH ONLY - v2.8.6 - BREVO HTTPS EMAIL - Dynamic Agency + Mobile Number - Limited view by role - No Tanglish
# Login: Emp Code + PIN | Change PIN included | Travel Desk only for People + Agency

# ASCEND - Travel Request Portal - REDESIGNED - Demo page style
# Features: People Excel/CSV Upload, Role-based views, Report Download (CSV), Agency AVIS + Bala
# Tabs via links (?tab=) - NO JS braces, so no SyntaxError. Run: python Travel-Tracker-Portal-Final.py
import json, os, time, re, urllib.parse, csv, io, hashlib, secrets
SECRET = os.environ.get('PORTAL_SECRET','ascend-travel-2026-secret')
TRAVEL_DESK_CODE='TRAVELDESK'
def _load_td_pin():
    try:
        import json as _j
        if __import__('os').path.exists('traveldesk_pin.json'):
            with open('traveldesk_pin.json') as _f: return str(_j.load(_f).get('pin','2026'))
    except: pass
    return os.environ.get('TRAVEL_DESK_PIN','2026')
TRAVEL_DESK_PIN=_load_td_pin()
def _save_td_pin(new_pin):
    global TRAVEL_DESK_PIN
    TRAVEL_DESK_PIN=str(new_pin)
    try:
        with open('traveldesk_pin.json','w') as _f: json.dump({'pin':str(new_pin)}, _f)
    except: pass



# --- Email Notifications via Outlook SMTP (Microsoft 365) ---
# Setup in Render Environment - OUTLOOK: SMTP_HOST=smtp.office365.com, SMTP_PORT=587,
# Setup in Render Environment - GMAIL: SMTP_HOST=smtp.gmail.com, SMTP_PORT=587,
# SMTP_USER=Travel Desk mail, SMTP_PASS=App Password, NOTIFY_EMAIL=Travel Desk mail
# No password is stored in code. If SMTP vars are missing, emails are skipped safely.
import smtplib
from email.mime.text import MIMEText

def _emp_email(emps, name):
    for e in emps:
        if str(e.get("name","")).strip().lower()==str(name or "").strip().lower() and e.get("email"):
            return e.get("email")
    return ""

def _agency_email(agencies, name):
    for a in (agencies or []):
        if str(a.get("name","")).strip().lower()==str(name or "").strip().lower() and a.get("email"):
            return a.get("email")
    return ""

def send_notify(subject, body, to_list):
    try:
        # --- Brevo HTTPS API (port 443) - works on Render where SMTP ports are blocked ---
        _brevo_key = os.environ.get("BREVO_API_KEY","").strip()
        if _brevo_key:
            try:
                import json as _json, urllib.request as _urlreq
                _from_email = os.environ.get("SMTP_USER","").strip() or os.environ.get("NOTIFY_EMAIL","").strip()
                _to_list_b = [{"email": x.strip()} for x in (to_list or []) if x and "@" in str(x)]
                if not _to_list_b:
                    print("Email skipped: no recipients for", subject, flush=True); return False
                _payload = _json.dumps({"sender": {"email": _from_email}, "to": _to_list_b, "subject": subject, "textContent": body}).encode()
                _req = _urlreq.Request("https://api.brevo.com/v3/smtp/email", data=_payload, headers={"api-key": _brevo_key, "Content-Type": "application/json", "Accept": "application/json"}, method="POST")
                with _urlreq.urlopen(_req, timeout=20) as _resp:
                    _resp.read()
                print("Email sent via Brevo:", subject, "->", to_list, flush=True); return True
            except Exception as _be:
                print("Email failed via Brevo:", _be, flush=True); return False
        host = os.environ.get("SMTP_HOST","").strip()
        user = os.environ.get("SMTP_USER","").strip()
        pwd = os.environ.get("SMTP_PASS","").strip()
        if not host or not user or not pwd:
            print("Email skipped: SMTP vars missing - HOST:", bool(host), "USER:", bool(user), "PASS:", bool(pwd))
            return False
        to_list = [x.strip() for x in (to_list or []) if x and "@" in str(x)]
        if not to_list:
            print("Email skipped: no recipients for", subject, flush=True)
            return False
        # de-duplicate, keep order
        seen=set(); to_list=[x for x in to_list if not (x in seen or seen.add(x))]
        port = int(os.environ.get("SMTP_PORT","587") or 587)
        # Render free instances often fail on IPv6 -> force IPv4 for SMTP
        _connect_host = host
        try:
            import socket as _socket
            _infos = _socket.getaddrinfo(host, port, _socket.AF_INET, _socket.SOCK_STREAM)
            if _infos:
                _connect_host = _infos[0][4][0]
                print("SMTP IPv4:", _connect_host, "for", host, flush=True)
        except Exception as _e:
            print("SMTP IPv4 resolve failed, using hostname:", _e, flush=True)
        msg = MIMEText(body, "plain", "utf-8")
        msg["Subject"] = subject
        msg["From"] = user
        msg["To"] = ", ".join(to_list)
        if port == 465:
            # SSL direct (port 465) - no STARTTLS
            _ctx = __import__("ssl").create_default_context()
            _ctx.check_hostname = False  # we connect via IPv4 IP, cert name check would fail on IP
            with smtplib.SMTP_SSL(_connect_host, port, timeout=20, context=_ctx) as s:
                s.ehlo(); s.login(user, pwd); s.sendmail(user, to_list, msg.as_string())
            print("Email sent:", subject, "->", to_list, flush=True); return True
        with smtplib.SMTP(_connect_host, port, timeout=20) as s:
            s.ehlo(); s.starttls(server_hostname=host); s.ehlo()
            s.login(user, pwd)
            s.sendmail(user, to_list, msg.as_string())
        print("Email sent:", subject, "->", to_list, flush=True)
        return True
    except Exception as e:
        print("Email failed: host=", host, "port=", port, "error=", e, flush=True)
        return False

def notify_for(action, r, emps, agencies=None):
    try:
        agencies = agencies if agencies is not None else load_json("agency_contacts.json", AGENCY_DEFAULT)
        td = os.environ.get("NOTIFY_EMAIL","").strip() or os.environ.get("SMTP_USER","").strip()
        req_email = _emp_email(emps, r.get("name",""))
        hod_email = _emp_email(emps, str(r.get("hod","")).split(" - ")[0].strip())
        ag_email = _agency_email(agencies, r.get("agency",""))
        print("Notify debug:", action, "HOD:", hod_email, "REQ:", req_email, "TD:", td, flush=True)
        base = "\n".join([
            "Employee: "+str(r.get("name",""))+" ("+str(r.get("dept",""))+")",
            "Travel Type: "+str(r.get("type","")),
            "Route: "+str(r.get("from_city",""))+" - "+str(r.get("to_city","")),
            "Date: "+str(r.get("date",""))+(" | Return: "+str(r.get("return_date","")) if r.get("return_date") else ""),
            "Time: "+str(r.get("time","")),
            ("Drop Time: "+str(r.get("drop_time","")) if r.get("drop_time") else ""),
            "Pickup: "+str(r.get("pickup","")),
            "Drop: "+str(r.get("drop","")),
            "Purpose: "+str(r.get("purpose","")),
            "Agency: "+str(r.get("agency","")),
            ("Preferred Flight: "+str(r.get("pref_flight","")) if r.get("pref_flight") else ""),
            ("Preferred Hotel: "+str(r.get("pref_hotel","")) if r.get("pref_hotel") else ""),
            "Status: "+str(r.get("status","")),
            ("Booking Ref: "+str(r.get("ref","")) if r.get("ref") else ""),
            "",
            "Please open the Travel Request Portal to take action.",
        ])
        if action=="new":
            send_notify("New Travel Request - "+str(r.get("name",""))+" - "+str(r.get("date","")), "A new travel request needs HOD approval.\n\n"+base, [hod_email, td])
        elif action=="hod_approved":
            send_notify("HOD Approved - "+str(r.get("name",""))+" - "+str(r.get("date","")), "HOD has approved. Travel Desk action needed.\n\n"+base, [td, req_email])
        elif action=="forwarded":
            send_notify("Travel Request Forwarded to "+str(r.get("agency",""))+" - "+str(r.get("name","")), "Travel Desk has forwarded this request to the agency.\n\n"+base, [ag_email, req_email, td])
        elif action=="book_by_me":
            send_notify("Travel Request Approved - Book by Me - "+str(r.get("name","")), "Travel Desk has approved. Please book directly.\n\n"+base, [req_email, td])
        elif action=="rejected":
            send_notify("Travel Request Rejected - "+str(r.get("name",""))+" - "+str(r.get("date","")), "This travel request was rejected. Please check the portal.\n\n"+base, [req_email, td])
        elif action=="booked":
            send_notify("Travel Booked - "+str(r.get("name",""))+" - Ref: "+str(r.get("ref","")), "Booking confirmed.\n\n"+base, [req_email, td])
    except Exception as e:
        print("Notify failed:", e, flush=True)

def default_pin(emp_code):
    d=''.join(c for c in str(emp_code) if c.isdigit())
    return d[-4:].zfill(4) if d else '1234'

def get_pin(e):
    return str(e.get('pin') or default_pin(e.get('emp_code','')))

def make_token(emp_code, pin):
    return emp_code+'|'+hashlib.sha256((emp_code+'|'+str(pin)+'|'+SECRET).encode()).hexdigest()[:32]

def check_token(token, emps):
    if not token: return None
    try: code, h = token.split('|',1)
    except: return None
    if code==TRAVEL_DESK_CODE:
        if make_token(code, TRAVEL_DESK_PIN)==token: return {'name':'Travel Desk','emp_code':code,'dept':'Travel Desk','role':'Travel Desk','email':'','phone':''}
        return None
    for e in emps:
        if e.get('emp_code')==code and make_token(code, get_pin(e))==token: return e
    return None

def parse_cookies(handler):
    c={}
    for part in (handler.headers.get('Cookie') or '').split(';'):
        if '=' in part:
            k,v=part.strip().split('=',1); c[k]=urllib.parse.unquote(v)
    return c
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import parse_qs, urlparse

DATA_DIR = os.environ.get("DATA_DIR","").strip()
SUPABASE_URL = os.environ.get("SUPABASE_URL","").strip().rstrip("/")
# If user pasted Data API URL ending with /rest/v1 or /rest/v1/, strip it - code adds it itself
if SUPABASE_URL.endswith("/rest/v1"): SUPABASE_URL = SUPABASE_URL[:-len("/rest/v1")]
SUPABASE_URL = SUPABASE_URL.rstrip("/")
SUPABASE_KEY = os.environ.get("SUPABASE_KEY","").strip()
def _supabase_enabled():
    return bool(SUPABASE_URL and SUPABASE_KEY)
def _supabase_key_for(fn):
    return {"employees.json":"employees","travel_requests.json":"requests","agency_contacts.json":"agencies"}.get(fn, fn)
SUPABASE_LAST_ERROR = {"read": "", "write": ""}
def _supabase_get(key):
    try:
        import urllib.request, urllib.error
        _url = SUPABASE_URL + "/rest/v1/portal_data?key=eq." + urllib.parse.quote(key) + "&select=data"
        _req = urllib.request.Request(_url, headers={"apikey": SUPABASE_KEY, "Authorization": "Bearer " + SUPABASE_KEY})
        with urllib.request.urlopen(_req, timeout=10) as _r:
            _rows = json.loads(_r.read().decode())
            if isinstance(_rows, list):
                if _rows and _rows[0].get("data") is not None:
                    SUPABASE_LAST_ERROR["read"] = ""
                    return _rows[0]["data"]
                SUPABASE_LAST_ERROR["read"] = ""
                return []
    except Exception as _e:
        try:
            _body = _e.read().decode() if hasattr(_e, "read") else ""
        except Exception:
            _body = ""
        SUPABASE_LAST_ERROR["read"] = str(_e) + " | " + _body[:300]
        print("Supabase read failed", key, SUPABASE_LAST_ERROR["read"], flush=True)
    return None
def _supabase_set(key, data):
    import urllib.request, urllib.error
    _body = json.dumps([{"key": key, "data": data}]).encode()
    _hdr = {"apikey": SUPABASE_KEY, "Authorization": "Bearer " + SUPABASE_KEY, "Content-Type": "application/json", "Prefer": "resolution=merge-duplicates,return=minimal"}
    # Try 1: POST upsert
    try:
        _url = SUPABASE_URL + "/rest/v1/portal_data?on_conflict=key"
        _req = urllib.request.Request(_url, data=_body, method="POST", headers=_hdr)
        with urllib.request.urlopen(_req, timeout=10) as _r:
            _r.read()
        SUPABASE_LAST_ERROR["write"] = ""
        return True
    except Exception as _e:
        try:
            _b = _e.read().decode() if hasattr(_e, "read") else ""
        except Exception:
            _b = ""
        SUPABASE_LAST_ERROR["write"] = "POST " + str(_e) + " | " + _b[:300]
        print("Supabase write POST failed", key, SUPABASE_LAST_ERROR["write"], flush=True)
    # Try 2: PATCH existing row (works when POST upsert is blocked)
    try:
        _url2 = SUPABASE_URL + "/rest/v1/portal_data?key=eq." + urllib.parse.quote(key)
        _body2 = json.dumps({"data": data}).encode()
        _req2 = urllib.request.Request(_url2, data=_body2, method="PATCH", headers=_hdr)
        with urllib.request.urlopen(_req2, timeout=10) as _r2:
            _r2.read()
        # PATCH returns 204 even when 0 rows matched, so check by reading back
        _chk = _supabase_get(key)
        if isinstance(_chk, list) and len(_chk) == len(data if isinstance(data, list) else []):
            SUPABASE_LAST_ERROR["write"] = ""
            return True
        # 0 rows matched -> fall through to plain POST insert
    except Exception as _e2:
        try:
            _b2 = _e2.read().decode() if hasattr(_e2, "read") else ""
        except Exception:
            _b2 = ""
        SUPABASE_LAST_ERROR["write"] += " | PATCH " + str(_e2) + " | " + _b2[:200]
        print("Supabase write PATCH failed", key, SUPABASE_LAST_ERROR["write"], flush=True)
    # Try 3: plain POST insert (no on_conflict)
    try:
        _url3 = SUPABASE_URL + "/rest/v1/portal_data"
        _req3 = urllib.request.Request(_url3, data=_body, method="POST", headers=_hdr)
        with urllib.request.urlopen(_req3, timeout=10) as _r3:
            _r3.read()
        SUPABASE_LAST_ERROR["write"] = ""
        return True
    except Exception as _e3:
        try:
            _b3 = _e3.read().decode() if hasattr(_e3, "read") else ""
        except Exception:
            _b3 = ""
        SUPABASE_LAST_ERROR["write"] += " | INSERT " + str(_e3) + " | " + _b3[:200]
        print("Supabase write INSERT failed", key, SUPABASE_LAST_ERROR["write"], flush=True)
    return False
def _path(fn):
    if DATA_DIR:
        try: os.makedirs(DATA_DIR, exist_ok=True)
        except Exception: pass
        return os.path.join(DATA_DIR, fn)
    return fn
def _load_local(fn, default):
    _p = _path(fn)
    if not os.path.exists(_p):
        try:
            with open(_p, "w") as f: json.dump(default, f, indent=2)
        except Exception: pass
        return list(default)
    try:
        with open(_p) as f: return json.load(f)
    except: return list(default)
def load_json(fn, default):
    _local = _load_local(fn, default)
    if _supabase_enabled():
        _d = _supabase_get(_supabase_key_for(fn))
        if isinstance(_d, list) and len(_d) > 0:
            return _d
        if isinstance(_d, list) and len(_d) == 0 and len(_local) > 0:
            # Supabase empty but local has data (old restore / failed write) -> use local and push it up
            _supabase_set(_supabase_key_for(fn), _local)
            return _local
        if _d is None:
            if len(_local) > 0:
                return _local
            _supabase_set(_supabase_key_for(fn), list(default))
            return list(default)
        return list(default)
    return _local
def save_json(fn, data):
    # Always keep local copy as backup, even when Supabase succeeds
    try:
        with open(_path(fn), "w") as f: json.dump(data, f, indent=2)
    except Exception as _e: print("Local save failed", fn, _e, flush=True)
    if _supabase_enabled():
        _supabase_set(_supabase_key_for(fn), data)

AGENCY_DEFAULT = [{"name":"AVIS","service":"Cab","email":"","phone":"","contact":"","notes":"Cab / Car Rental"},{"name":"Bala Travels","service":"Flight + Hotel + Cab","email":"","phone":"","contact":"","notes":"Flight + Hotel + Cab - all travel bookings"}]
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
    return "Hi "+str(r.get("agency") or "Agency")+" Team, Approved cab booking. Employee: "+str(r.get("name",""))+" ("+str(r.get("dept",""))+") | Date: "+str(r.get("date",""))+" | Pickup: "+str(r.get("pickup",""))+" -> Drop: "+str(r.get("drop",""))+" | Time: "+str(r.get("time",""))+" | Purpose: "+str(r.get("purpose",""))+" | Mobile: "+str(r.get("phone","") or "")+" Please confirm. Thanks!"

CSS = """
html{scroll-behavior:auto}*{box-sizing:border-box}body{margin:0;font-family:Inter,system-ui,Arial;background:#eef2f7;color:#0f172a}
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
.req,#people-list,#agency-list{scroll-margin-top:12px}.card{background:#fff;border:1px solid #e2e8f0;border-radius:14px;padding:16px;box-shadow:0 2px 10px rgba(15,23,42,.05)}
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

def render(reqs, emps, q="", tab="request", who="", f_month="", f_dept="", f_type="", f_status="", f_agency="", agencies=None):
    if agencies is None: agencies = AGENCY_DEFAULT
    hods = hods_from(emps)
    def cnt(s):
        if s=="Pending": return sum(1 for r in visible if r["status"] in ("Pending HOD Approval","Pending Travel Desk Approval"))
        return sum(1 for r in visible if r["status"]==s)
    # Who am I - role based
    who_obj = who if isinstance(who, dict) else next((e for e in emps if e["name"]==who), None)
    who = who_obj.get("name","") if who_obj else ""
    who_role = who_obj.get("role","") if who_obj else ""
    who_dept = who_obj.get("dept","") if who_obj else ""
    _emp_list = emps if (who_obj and who_obj.get("role")=="Travel Desk") else [e for e in emps if e["name"]==who]
    _show_role_opt = (who_obj and who_obj.get("role")=="Travel Desk")
    emp_opts = "".join(['<option value="'+e["name"]+'|'+e.get("dept","")+'">'+e["name"]+' - '+e.get("dept","")+(' ('+e.get("role","")+')' if _show_role_opt else '')+'</option>' for e in _emp_list])
    agency_opts = '<option value="" selected disabled>Select Agency</option>' + "".join(['<option>'+a.get("name","")+'</option>' for a in agencies])
    # Lock Approver to Reporting Manager: if logged-in user has a Reporting Manager, show ONLY that manager.
    # This stops employees picking any Approver. Travel Desk still sees all (they create for anyone).
    _my_mgr = (who_obj.get("manager","") or "").strip() if who_obj else ""
    _my_mgr_code = (who_obj.get("manager_code","") or "").strip() if who_obj else ""
    _mgr_emp = None
    if _my_mgr_code:
        _mgr_emp = next((e for e in emps if e.get("emp_code","")==_my_mgr_code), None)
    if not _mgr_emp and _my_mgr:
        _mgr_emp = next((e for e in emps if e.get("name","")==_my_mgr), None)
    if who_obj and who_obj.get("role")!="Travel Desk" and _mgr_emp:
        hod_opts = '<option>'+_mgr_emp["name"]+' - '+_mgr_emp.get("dept","")+'</option>'
    elif who_obj and who_obj.get("role")!="Travel Desk" and _my_mgr:
        hod_opts = '<option>'+_my_mgr+'</option>'
    else:
        hod_opts = "".join(['<option>'+h["name"]+' - '+h["dept"]+'</option>' for h in hods])
    who_opts = '<option value="">-- I am Travel Desk (see all) --</option>' + "".join(['<option value="'+e["name"]+'"'+(' selected' if e["name"]==who else '')+'>'+e["name"]+' - '+e.get("role","")+' - '+e.get("dept","")+'</option>' for e in emps])
    # Filter requests by role
    visible = reqs
    if who_obj:
        if who_role=="Travel Desk": visible = reqs
        elif who_role=="Requestor": visible = [r for r in reqs if r["name"]==who]
        elif who_role=="Approver": visible = [r for r in reqs if (r["name"]==who or str(r.get("hod","")).split(" - ")[0].strip().lower()==who.lower())]
        elif who_role=="Both": visible = [r for r in reqs if (r["name"]==who or str(r.get("hod","")).split(" - ")[0].strip().lower()==who.lower())]
        elif who_role=="Senior Approver": visible = [r for r in reqs if (r["name"]==who or str(r.get("hod","")).split(" - ")[0].strip().lower()==who.lower() or r["name"] in [e["name"] for e in emps if e.get("role") in ("Approver","Both","Senior Approver")])]
    visible = [r for r in visible if q.lower() in r["name"].lower()]
    # Report filters
    rep = visible
    if f_month: rep = [r for r in rep if r.get("date","").startswith(f_month)]
    if f_dept: rep = [r for r in rep if r.get("dept","")==f_dept]
    if f_type: rep = [r for r in rep if r.get("type","")==f_type]
    if f_status=="Forwarded to Agency": rep = [r for r in rep if r.get("status","").startswith("Forwarded to ")]
    elif f_status: rep = [r for r in rep if r.get("status","")==f_status]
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
        elif r["status"].startswith("Forwarded to"):
            _ag = next((a for a in agencies if a.get("name","")==r.get("agency","")), {})
            _msg = avis_msg(r)
            _wa = ''
            if _ag.get("phone"): _wa = '<a class="wa" href="https://wa.me/91'+str(_ag.get("phone",""))+'?text='+urllib.parse.quote(_msg)+'" target="_blank">Send WhatsApp to '+r.get("agency","")+'</a> '
            _ml = ''
            if _ag.get("email"): _ml = '<a class="mail" href="mailto:'+str(_ag.get("email",""))+'?subject='+urllib.parse.quote('Cab Booking - '+r.get("name","")+' - '+r.get("date",""))+'&body='+urllib.parse.quote(_msg)+'">Send Email to '+r.get("agency","")+'</a>'
            _nocon = '' if (_wa or _ml) else '<p class="muted">No WhatsApp / Email saved for '+r.get("agency","")+'. Add it in Agency Contacts tab, then this button will appear.</p>'
            btn='<div class="muted">Forwarded to '+r.get("agency","")+' - Cab</div><div class="row">'+_wa+_ml+'</div>'+_nocon+'<div class="row"><form method="post" action="/complete" style="display:inline"><input type="hidden" name="id" value="'+str(r["id"])+'"><button class="grey">Mark as Completed</button></form></div><p class="muted">'+_msg+'</p>'
        elif r["status"]=="Approved - Book by Me":
            btn='<form method="post" action="/book"><input type="hidden" name="id" value="'+str(r["id"])+'"><input name="ref" placeholder="Enter PNR / Hotel Confirmation" required><button class="green">Mark as Booked</button></form>'
        elif r["status"]=="Booked":
            btn='<form method="post" action="/complete"><input type="hidden" name="id" value="'+str(r["id"])+'"><button class="grey">Mark as Completed</button></form>'
        cards += '<div class="card req" id="req-'+str(r["id"])+'"><span class="badge">'+r.get("status","")+'</span> <span class="badge">'+r.get("type","")+'</span> <span class="badge">'+r.get("agency","")+'</span><h3>'+r.get("name","")+' - '+r.get("dept","")+'</h3><div class="muted"><b>'+r.get("from_city","")+' - '+r.get("to_city","")+'</b><br>Date: '+r.get("date","")+' | Time: '+r.get("time","")+(' | Drop Time: '+r.get("drop_time","") if r.get("drop_time") else '')+(' | Hotel Location: '+r.get("hotel_location","") if r.get("hotel_location") else '')+(' | Drop Time: '+r.get("drop_time","") if r.get("drop_time") else '')+' | Pax: '+str(r.get("pax",""))+'<br>Pickup: '+r.get("pickup","")+'<br>Drop: '+r.get("drop","")+'<br>Purpose: '+r.get("purpose","")+('<br>Preferred Flight: '+r.get("pref_flight","") if r.get("pref_flight") else '')+('<br>Preferred Hotel: '+r.get("pref_hotel","") if r.get("pref_hotel") else '')+'<br>HOD: '+r.get("hod","")+'<br>Mobile: '+next((e.get("phone","") for e in emps if e.get("name","")==r.get("name","")), "")+'<br>'+('<b>Booking Ref: '+r.get("ref","")+'</b>' if r.get("ref") else '')+'</div>'+btn+'</div>'
    emp_rows="".join(['<tr><td>'+e["name"]+'</td><td>'+e.get("emp_code","")+'</td><td>'+e.get("dept","")+'</td><td>'+e.get("role","")+'</td><td>'+(e.get("manager","") or "-")+('<br><span class="muted">'+e.get("manager_code","")+'</span>' if e.get("manager_code") else '')+'</td><td>'+e.get("email","")+'</td><td>'+e.get("phone","")+'</td><td><b>PIN: '+get_pin(e)+'</b><br><span class="muted">Default = Emp Code last 4 digits</span></td><td><form method="post" action="/del_emp"><input type="hidden" name="name" value="'+e["name"]+'"><button class="red small">Remove</button></form></td></tr>' for e in emps])
    rep_rows="".join(['<tr><td>'+r.get("date","")+'</td><td>'+r.get("name","")+'</td><td>'+r.get("dept","")+'</td><td>'+r.get("type","")+'</td><td>'+r.get("from_city","")+' - '+r.get("to_city","")+'</td><td>'+r.get("status","")+'</td><td>'+r.get("agency","")+'</td><td>'+r.get("ref","")+'</td></tr>' for r in rep])
    # Build panels as plain strings - no f-string for HTML
    _is_td_tab = (who_obj and who_obj.get("role")=="Travel Desk")
    _is_senior_tab = (who_obj and who_obj.get("role")=="Senior Approver")
    tabs_html = tab_link("request",tab,"New Request") + tab_link("approvals",tab,"Requests / Approvals")
    if _is_td_tab: tabs_html += tab_link("people",tab,"People + Excel Upload") + tab_link("agency",tab,"Agency Contacts")
    if _is_td_tab or _is_senior_tab: tabs_html += tab_link("reports",tab,"Reports")
    _role = who_obj.get('role','') if who_obj else ''
    _is_td_bar = (who_obj and who_obj.get('role')=='Travel Desk')
    _who_line = who + ' | ' + str(who_obj.get('emp_code','') if who_obj else '') + (' | ' + _role if _is_td_bar else '') + ' | ' + str(who_obj.get('dept','') if who_obj else '')
    _who_note = 'Requestor sees only their own requests. Approver sees only their own department approvals. Senior Approver sees HOD travel. Travel Desk sees all.' if _is_td_bar else ''
    who_bar = '<div class="card" style="display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap"><div><b>Logged in:</b> '+_who_line+('<br><span class="muted">'+_who_note+'</span>' if _who_note else '')+'</div><a href="/change-pin" style="background:#fff;color:#0e4a7a;padding:9px 12px;border-radius:8px;text-decoration:none;font-weight:800;font-size:13px">Change PIN</a><form method="post" action="/logout" style="margin:0"><button class="red">Logout</button></form></div>'
    request_panel = '<div class="grid"><div class="card"><h2>New Travel Request</h2><form method="post" action="/add" onsubmit="if(!document.getElementById(\"cbCab\").checked&&!document.getElementById(\"cbFlight\").checked&&!document.getElementById(\"cbHotel\").checked){alert(\"Please select at least one Travel Type - Cab / Flight / Hotel\");return false;}"><label>Employee Name</label><select name="emp">'+emp_opts+'</select><label>Approver / Reporting Manager - locked to your Reporting Manager</label><select name="hod">'+hod_opts+'</select><label>Travel Type - tick one or more</label><div style="display:flex;gap:16px;flex-wrap:wrap;margin:6px 0 12px"><label style="display:flex;gap:6px;align-items:center;font-weight:600"><input type="checkbox" id="cbCab" onchange="updType()"> Cab</label><label style="display:flex;gap:6px;align-items:center;font-weight:600"><input type="checkbox" id="cbFlight" onchange="updType()"> Flight</label><label style="display:flex;gap:6px;align-items:center;font-weight:600"><input type="checkbox" id="cbHotel" onchange="updType()"> Hotel</label></div><input type="hidden" name="type" id="typeHidden" value=""><div id="typeHint" style="background:#fff7e6;border:1px solid #f5c86b;padding:10px 12px;border-radius:8px;margin:8px 0;font-size:13px">👆 Please tick at least one Travel Type above - Cab / Flight / Hotel - then the relevant fields will appear.</div><div id="travelFields" style="display:none"><div id="agencyBox"><label>Agency - Choose cab vendor (list from Agency Contacts - you can add / change vendors there)</label><select name="agency" id="agencySel"' + agency_opts + '</select></div><div id="flightBox" style="display:none"><label>Preferred Flight - by Requestor (e.g. IndiGo 6E 123, Air India AI 456, or Preferred Airline / Time)</label><input name="pref_flight" placeholder="e.g. IndiGo 6E 123 - Morning flight preferred"></div><div id="hotelBox" style="display:none"><label>Preferred Hotel - by Requestor (e.g. Taj, ITC, Lemon Tree - City / Area)</label><input name="pref_hotel" placeholder="e.g. Lemon Tree, Bangalore - near office"></div><script>function updType(){var cab=document.getElementById("cbCab").checked;var fl=document.getElementById("cbFlight").checked;var ht=document.getElementById("cbHotel").checked;var v="";if(cab&&fl&&ht){v="Cab + Flight + Hotel";}else if(fl&&ht){v="Flight + Hotel";}else if(fl&&cab){v="Flight + Cab";}else if(cab&&ht){v="Cab + Hotel";}else if(cab){v="Cab";}else if(fl){v="Flight";}else if(ht){v="Hotel";}document.getElementById("typeHidden").value=v;var anySel=(cab||fl||ht);document.getElementById("travelFields").style.display=anySel?"block":"none";document.getElementById("typeHint").style.display=anySel?"none":"block";document.getElementById("agencyBox").style.display=cab?"block":"none";document.getElementById("flightBox").style.display=fl?"block":"none";document.getElementById("hotelBox").style.display=ht?"block":"none";var ag=document.getElementById("agencySel");if(ag){ag.required=cab;if(!cab){ag.value="";}}document.getElementById("cabTimeBox").style.display=cab?"block":"none";document.getElementById("cabLocBox").style.display=cab?"block":"none";document.getElementById("cityBox").style.display=(fl||cab)?"block":"none";document.getElementById("hotelLocBox").style.display=ht?"block":"none";var pt=document.getElementById("pickupTime");if(pt){pt.required=cab;if(!cab){pt.value="";}}var dt=document.getElementById("dropTime");if(dt&&!cab){dt.value="";}var pl=document.getElementById("pickupLoc");if(pl){pl.required=cab;if(!cab){pl.value="";}}var dl=document.getElementById("dropLoc");if(dl){dl.required=cab;if(!cab){dl.value="";}}var fc=document.getElementById("fromCity");if(fc&&!(fl||cab)){fc.value="";}var tc=document.getElementById("toCity");if(tc&&!(fl||cab)){tc.value="";}var hl=document.getElementById("hotelLoc");if(hl){hl.required=ht;if(!ht){hl.value="";}}}updType();</script><div id="cityBox"><label>From City</label><input name="from_city" id="fromCity" placeholder="Chennai"><label>To City</label><input name="to_city" id="toCity" placeholder="Bengaluru"></div><label>Travel Date</label><input name="date" type="date"><label>Return Date</label><input name="return_date" type="date"><div id="hotelLocBox" style="display:none"><label>Hotel Location / City *</label><input name="hotel_location" id="hotelLoc" placeholder="e.g. Bangalore - MG Road / near office"></div><div id="cabTimeBox"><label>Pickup Time - Cab only *</label><input name="time" id="pickupTime" type="time"><label>Drop Time - Cab only</label><input name="drop_time" id="dropTime" type="time"></div><div id="cabLocBox"><label>Pickup Location - Cab only *</label><input name="pickup" id="pickupLoc" placeholder="Office / Home"><label>Drop Location - Cab only *</label><input name="drop" id="dropLoc" placeholder="Airport / Hotel"></div><label>Passengers</label><input name="pax" type="number" value="1"><label>Purpose * (mandatory)</label><textarea name="purpose" placeholder="Client meeting..." required></textarea><button class="primary">Submit Request</button></div></form></div><div><div class="card"><h2>Requests</h2><form method="get"><input type="hidden" name="tab" value="request"><input type="hidden" name="who" value="'+who+'"><input name="q" value="'+q+'" placeholder="Search by employee name..."><button>Search</button></form><br>'+(cards or '<p>No requests</p>')+'</div></div></div>'
    approvals_panel = '<div class="card"><h2>Requests / Approvals</h2><form method="get"><input type="hidden" name="tab" value="approvals"><input type="hidden" name="who" value="'+who+'"><input name="q" value="'+q+'" placeholder="Search by employee name..."><button>Search</button></form><br>'+(cards or '<p>No requests</p>')+'</div>'
    people_panel = '<div class="card"><h2>People List + Excel Upload - Travel Desk Only</h2><p class="muted">Excel format: Name | Emp Code | Department | Role | Email | Mobile Number | Reporting Manager | Manager Emp Code. Role must be Requestor / Approver / Both / Senior Approver. Reporting Manager = who approves this employee. HODs: put Senior Approver as manager. Senior Approver: leave Manager blank. Steps: 1) Download Template 2) Fill in Excel 3) Save As CSV 4) Upload CSV here.</p><div class="row"><a class="mail" href="/template.csv">Download Template CSV</a> <a class="mail" href="/backup">Download Full Backup (Employees + Requests + Agencies)</a></div><div class="card" style="margin-top:12px"><h3>Restore Backup</h3><p class="muted">If data ever resets, upload the backup file you downloaded here. It will bring back Employees + Requests + Agencies.</p><form method="post" action="/restore_backup" enctype="multipart/form-data"><label>Backup file (.json)</label><input type="file" name="file" accept=".json" required><button class="primary">Restore Backup</button></form></div><br><form method="post" action="/upload_csv" enctype="multipart/form-data"><label>Upload CSV file (from Excel Save As CSV)</label><input type="file" name="file" accept=".csv" required><button class="primary">Upload People CSV - Replaces List</button></form><p class="muted">Upload replaces the full People List. Keep a copy of your Excel.</p><br><h3>Add One Person</h3><form method="post" action="/add_emp"><input name="name" placeholder="Name" required><input name="emp_code" placeholder="Emp Code - e.g. EMP001"><input name="dept" placeholder="Department" required><input name="email" placeholder="Email"><input name="phone" placeholder="Mobile Number - 9876543210"><input name="manager" placeholder="Reporting Manager - e.g. Rajesh"><input name="manager_code" placeholder="Manager Emp Code - e.g. HOD001"><select name="role"><option>Requestor</option><option>Approver</option><option>Both</option><option>Senior Approver</option></select><button class="primary">Add Person</button></form><br><table id="people-list"><tr><th>Name</th><th>Emp Code</th><th>Dept</th><th>Role</th><th>Manager</th><th>Email</th><th>Mobile Number</th><th></th></tr>'+emp_rows+'</table></div>'
    report_qs = "month="+urllib.parse.quote(f_month)+"&dept="+urllib.parse.quote(f_dept)+"&type="+urllib.parse.quote(f_type)+"&status="+urllib.parse.quote(f_status)+"&agency="+urllib.parse.quote(f_agency)
    reports_panel = '<div class="card"><h2>Reports - Travel Desk</h2><form method="get"><input type="hidden" name="tab" value="reports"><label>Month (YYYY-MM, e.g. 2026-12 - leave blank for all)</label><input name="month" value="'+f_month+'" placeholder="2026-12"><label>Department</label><select name="dept"><option value="">All Departments</option>'+dept_opts+'</select><label>Travel Type</label><select name="type"><option value="">All Types</option><option'+(' selected' if f_type=="Cab" else '')+'>Cab</option><option'+(' selected' if f_type=="Flight" else '')+'>Flight</option><option'+(' selected' if f_type=="Hotel" else '')+'>Hotel</option><option'+(' selected' if f_type=="Flight + Hotel" else '')+'>Flight + Hotel</option><option'+(' selected' if f_type=="Cab + Flight + Hotel" else '')+'>Cab + Flight + Hotel</option></select><label>Status</label><select name="status"><option value="">All Status</option><option'+(' selected' if f_status=="Pending HOD Approval" else '')+'>Pending HOD Approval</option><option'+(' selected' if f_status=="Pending Travel Desk Approval" else '')+'>Pending Travel Desk Approval</option><option'+(' selected' if f_status=="Forwarded to Agency" else '')+'>Forwarded to Agency</option><option'+(' selected' if f_status=="Approved - Book by Me" else '')+'>Approved - Book by Me</option><option'+(' selected' if f_status=="Booked" else '')+'>Booked</option><option'+(' selected' if f_status=="Completed" else '')+'>Completed</option><option'+(' selected' if f_status=="Rejected" else '')+'>Rejected</option></select><label>Agency</label><select name="agency"><option value="">All Agencies</option><option'+(' selected' if f_agency=="AVIS" else '')+'>AVIS</option><option'+(' selected' if f_agency=="Bala Travels" else '')+'>Bala Travels</option></select><button class="primary">Show Report</button></form><br><div class="row"><a class="mail" href="/report.csv?'+report_qs+'">Download Report Excel (CSV)</a></div><p class="muted">Showing '+str(len(rep))+' requests with current filters. CSV opens in Excel.</p><table><tr><th>Date</th><th>Employee</th><th>Dept</th><th>Type</th><th>Route</th><th>Status</th><th>Agency</th><th>Ref</th></tr>'+(rep_rows or '<tr><td colspan="8">No data for filters</td></tr>')+'</table></div>'
    people_panel += '<div class="card" style="margin-top:12px"><h3>Reset PIN - Travel Desk only</h3><form method="post" action="/reset_pin"><label>Emp Code</label><input name="emp_code" placeholder="EMP001" required><label>New PIN - 4 digits</label><input name="pin" placeholder="e.g. 4521" maxlength="4" required><button class="primary">Reset PIN</button></form><p class="muted">If a PIN is forgotten, the Travel Desk can set a new PIN here.</p></div>'
    # Editable Agency Contacts - full vendor management
    ag_rows = ""
    for ag in agencies:
        nm = ag.get("name","")
        wa_link = ""
        if ag.get("phone"):
            wa_link = '<a class="wa" href="https://wa.me/91' + ag.get("phone","") + '" target="_blank">WhatsApp</a> '
        mail_link = ""
        if ag.get("email"):
            mail_link = '<a class="mail" href="mailto:' + ag.get("email","") + '">Send Email</a>'
        ag_rows += '<div class="card" style="margin-bottom:12px"><h3>' + nm + ' - ' + ag.get("service","") + '</h3><form method="post" action="/save_agency"><input type="hidden" name="name" value="' + nm + '"><label>Vendor Name</label><input value="' + nm + '" disabled><p class="muted">To change the name, delete this vendor and add it again as a new vendor.</p><label>Service - What does this vendor do? (e.g. Cab / Flight + Hotel + Cab / Flight Only)</label><input name="service" value="' + ag.get("service","") + '" placeholder="Cab / Flight + Hotel + Cab"><label>Email</label><input name="email" value="' + ag.get("email","") + '" placeholder="vendor@example.com"><label>WhatsApp Number - 10 digits, no +91</label><input name="phone" value="' + ag.get("phone","") + '" placeholder="9876543210"><label>Contact Person Name</label><input name="contact" value="' + ag.get("contact","") + '" placeholder="Contact person"><label>Notes</label><input name="notes" value="' + ag.get("notes","") + '"><button class="primary">Save ' + nm + ' Details</button></form><div class="row">' + wa_link + mail_link + '</div><form method="post" action="/del_agency" onsubmit="return confirm(\'Delete this vendor?\')"><input type="hidden" name="name" value="' + nm + '"><button class="red">Delete This Vendor</button></form><p class="muted">Saved: ' + (ag.get("email","") or "No email yet") + ' | ' + (ag.get("phone","") or "No WhatsApp yet") + '</p></div>'
    add_vendor = '<div class="card"><h3>Add New Vendor - Add a new agency here in the future</h3><form method="post" action="/add_agency"><label>Vendor Name - e.g. New Travels</label><input name="name" placeholder="Vendor Name" required><label>Service - e.g. Cab / Flight + Hotel / Cab + Flight + Hotel</label><input name="service" placeholder="Cab / Flight + Hotel + Cab" required><label>Email</label><input name="email" placeholder="vendor@example.com"><label>WhatsApp Number</label><input name="phone" placeholder="9876543210"><label>Contact Person</label><input name="contact" placeholder="Contact person"><label>Notes</label><input name="notes" placeholder="Notes"><button class="primary">Add New Vendor</button></form><p class="muted">Once added, the new vendor will appear automatically in the Agency dropdown in New Request. No code change is needed.</p></div>'
    agency_panel = '<div class="card" id="agency-list"><h2>Agency / Vendor Contacts - You Can Add / Edit / Delete Here</h2><p class="muted">AVIS and Bala Travels are added as examples by default. If a vendor changes in the future, edit it here, or delete it and add a new one. The Agency list in the request form will update automatically.</p>' + ag_rows + add_vendor + '</div>'
    body = ""
    _is_td2 = (who_obj and who_obj.get('role')=='Travel Desk')
    if tab=='reports' and not (who_obj and who_obj.get('role') in ('Travel Desk','Senior Approver')):
        body = '<div class="card"><h2>Access denied</h2><p class="muted">Reports can only be viewed by the Travel Desk and Senior Approver. Requestor and Approver have limited view.</p></div>'
        html_td = "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><title>Ascend - Travel Request Portal</title><style>"+CSS+"</style></head><body><div class=\"wrap\"><div class=\"tabs\">"+tabs_html+"</div>"+who_bar+"<div style=\"margin-top:14px\">"+body+"</div></div></body></html>"
        return html_td
    if tab in ('people','agency') and not _is_td2:
        body = '<div class="card"><h2>Access denied</h2><p class="muted">People and Agency Contacts can only be viewed and edited by the Travel Desk. You can only view your own requests / approvals.</p></div>'
        html_td = "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>Ascend - Travel Request Portal</title><style>"+CSS+"</style></head><body><header><div class=\"in\"><img src=\"/logo.png\" onerror=\"this.style.display='none'\"><div><h1>Ascend Performance Materials India Pvt Ltd</h1><p>Travel Request Portal</p></div></div></header><div class=\"wrap\"><div class=\"tabs\">"+tabs_html+"</div>"+who_bar+"<div style=\"margin-top:14px\">"+body+"</div></div></body></html>"
        return html_td
    if tab=="request": body = request_panel
    elif tab=="approvals": body = approvals_panel
    elif tab=="people": body = people_panel
    elif tab=="reports": body = reports_panel
    elif tab=="agency": body = agency_panel
    else: body = request_panel
    html = "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>Ascend - Travel Request Portal</title><style>"+CSS+"</style></head><body><header><div class=\"in\"><img src=\"/logo.png\" onerror=\"this.style.display='none'\"><div><h1>Ascend Performance Materials India Pvt Ltd</h1><p>One place to request, approve and manage business travel</p></div></div></header><div class=\"wrap\"><div class=\"tabs\">"+tabs_html+"</div>"+who_bar+"<div class=\"stats\" style=\"margin-top:14px\"><div class=\"card\"><b>"+str(len(visible))+"</b><br>Total</div><div class=\"card\"><b>"+str(cnt("Pending"))+"</b><br>Pending</div><div class=\"card\"><b>"+str(sum(1 for r in visible if r["status"].startswith("Forwarded to")))+"</b><br>Forwarded to Agency</div><div class=\"card\"><b>"+str(cnt("Approved - Book by Me"))+"</b><br>Book by Me</div><div class=\"card\"><b>"+str(cnt("Booked"))+"</b><br>Booked</div><div class=\"card\"><b>"+str(cnt("Completed"))+"</b><br>Completed</div></div><div style=\"margin-top:14px\">"+body+"</div></div></body></html>"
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
        rows.append({"name":name,"emp_code":g("Emp Code","EmpCode","Emp_Code"),"dept":g("Department","Dept"),"role":g("Role") or "Requestor","email":g("Email"),"phone":g("Mobile Number","Mobile","WhatsApp Number","WhatsApp","Phone"),"manager":g("Reporting Manager","Manager","Manager Name"),"manager_code":g("Manager Emp Code","Manager Code")})
    return rows

class H(BaseHTTPRequestHandler):
    def do_GET(self):
        parsed = urlparse(self.path); qs = parse_qs(parsed.query)
        def qv2(k): return qs.get(k,[""])[0]
        if parsed.path not in ("/login","/logo.png"):
            emps0 = load_json("employees.json", EMP_DEFAULT)
            me0 = check_token(parse_cookies(self).get("session",""), emps0)
            if not me0:
                self.send_response(303); self.send_header("Location","/login"); self.send_header("Set-Cookie","session=; Path=/; Max-Age=0"); self.end_headers(); return
        if parsed.path == "/change-pin":
            emps_c = load_json("employees.json", EMP_DEFAULT)
            me_c = check_token(parse_cookies(self).get("session",""), emps_c)
            cp_html = "<!DOCTYPE html><html><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>Change PIN - Ascend Travel Portal</title><style>"+CSS+"</style></head><body><header><div class='in'><img src='/logo.png' onerror=\"this.style.display='none'\"><div><h1>Ascend Performance Materials India Pvt Ltd</h1><p>Travel Request Portal</p></div></div></header><div class='wrap'><div class='card' style='max-width:440px;margin:30px auto'><h2>Change PIN</h2><p class='muted'>Logged in as: <b>"+(me_c.get('name','') if me_c else '')+" ("+(me_c.get('emp_code','') if me_c else '')+")</b><br>You can only change your own PIN.</p><form method='post' action='/change-pin'><label>Current PIN</label><input name='old_pin' type='password' maxlength='4' required><label>New PIN - 4 digits</label><input name='new_pin' type='password' inputmode='numeric' maxlength='4' required><label>Confirm New PIN</label><input name='confirm_pin' type='password' inputmode='numeric' maxlength='4' required><button class='primary'>Change PIN</button></form><p class='muted'><a href='/?tab=request'>Back to Portal</a></p></div></div></body></html>"
            self.send_response(200); self.send_header("Content-Type","text/html"); self.end_headers(); self.wfile.write(cp_html.encode()); return
        if parsed.path == "/login":
            emps0 = load_json("employees.json", EMP_DEFAULT)
            me0 = check_token(parse_cookies(self).get("session",""), emps0)
            if me0:
                self.send_response(303); self.send_header("Location","/?tab=request"); self.end_headers(); return
            login_html = "<!DOCTYPE html><html><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>Login - Ascend Travel Portal</title><style>"+CSS+"</style></head><body><header><div class='in'><img src='/logo.png' onerror=\"this.style.display='none'\"><div><h1>Ascend Performance Materials India Pvt Ltd</h1><p>Travel Request Portal</p></div></div></header><div class='wrap'><div class='card' style='max-width:440px;margin:30px auto'><h2>Login</h2><p class='muted' style='font-size:11px'>English Version - v2.5 - Limited view by role</p><p class='muted'>Please log in using your Emp Code and PIN. No one can view another person's login.</p><form method='post' action='/login'><label>Emp Code</label><input name='emp_code' placeholder='e.g. EMP001' required><label>PIN - 4 digits</label><input name='pin' type='password' inputmode='numeric' maxlength='4' placeholder='4-digit PIN' required><button class='primary'>Login</button></form><div class='notice' style='margin-top:12px'><b>First time?</b><br>For first-time login, please collect your PIN from the Travel Desk.<br>If you do not know your PIN, please contact the Travel Desk. The Travel Desk will set / reset your PIN.</div></div></div></body></html>"
            self.send_response(200); self.send_header("Content-Type","text/html"); self.end_headers(); self.wfile.write(login_html.encode()); return
        if parsed.path == "/logout":
            self.send_response(303); self.send_header("Location","/login"); self.send_header("Set-Cookie","session=; Path=/; Max-Age=0"); self.end_headers(); return

        def qv(k): return qs.get(k,[""])[0]
        if parsed.path == "/logo.png":
            try:
                with open("ascend_logo.png","rb") as f: data=f.read()
                self.send_response(200); self.send_header("Content-Type","image/png"); self.send_header("Content-Length",str(len(data))); self.end_headers(); self.wfile.write(data); return
            except:
                self.send_response(404); self.end_headers(); return
        if parsed.path == "/backup":
            _b = {"employees": load_json("employees.json", EMP_DEFAULT), "requests": load_json("travel_requests.json", REQ_DEFAULT), "agencies": load_json("agency_contacts.json", AGENCY_DEFAULT)}
            _body = json.dumps(_b, indent=2).encode()
            self.send_response(200); self.send_header("Content-Type","application/json"); self.send_header("Content-Disposition","attachment; filename=ascend-travel-portal-backup.json"); self.send_header("Content-Length", str(len(_body))); self.end_headers(); self.wfile.write(_body); return
        if parsed.path == "/template.csv":
            out = "Name,Emp Code,Department,Role,Email,Mobile Number,Reporting Manager,Manager Emp Code\nPriya Sharma,EMP001,Sales,Requestor,priya@ascend.com,9876543210,Rajesh,HOD001\nArun Kumar,EMP002,Operations,Requestor,arun@ascend.com,9876543211,Meena,HOD002\nRajesh,HOD001,Sales,Approver,rajesh@ascend.com,9876543212,Suresh,MGR001\nMeena,HOD002,Operations,Approver,meena@ascend.com,9876543213,Suresh,MGR001\nSuresh,MGR001,HR,Senior Approver,suresh@ascend.com,9876543214,,\n"
            self.send_response(200); self.send_header("Content-Type","text/csv"); self.send_header("Content-Disposition","attachment; filename=Employee_HOD_List_Template.csv"); self.end_headers(); self.wfile.write(out.encode()); return
        if parsed.path == "/report.csv":
            _me_csv = check_token(parse_cookies(self).get("session",""), load_json("employees.json", EMP_DEFAULT))
            if not _me_csv or _me_csv.get("role") not in ("Travel Desk","Senior Approver"):
                self.send_response(303); self.send_header("Location","/?tab=request"); self.end_headers(); return
            reqs = load_json("travel_requests.json", REQ_DEFAULT)
            f_month=qv("month"); f_dept=qv("dept"); f_type=qv("type"); f_status=qv("status"); f_agency=qv("agency")
            rep=reqs
            if f_month: rep=[r for r in rep if r.get("date","").startswith(f_month)]
            if f_dept: rep=[r for r in rep if r.get("dept","")==f_dept]
            if f_type: rep=[r for r in rep if r.get("type","")==f_type]
            if f_status=="Forwarded to Agency": rep=[r for r in rep if r.get("status","").startswith("Forwarded to ")]
            elif f_status: rep=[r for r in rep if r.get("status","")==f_status]
            if f_agency: rep=[r for r in rep if r.get("agency","")==f_agency]
            buf=io.StringIO(); w=csv.writer(buf); w.writerow(["Req ID","Date","Employee","Department","HOD","Travel Type","From","To","Return Date","Purpose","Status","Agency","Booking Ref"])
            for r in rep: w.writerow([r.get("id",""),r.get("date",""),r.get("name",""),r.get("dept",""),r.get("hod",""),r.get("type",""),r.get("from_city",""),r.get("to_city",""),r.get("return_date",""),r.get("purpose",""),r.get("status",""),r.get("agency",""),r.get("ref","")])
            data=buf.getvalue().encode()
            self.send_response(200); self.send_header("Content-Type","text/csv"); self.send_header("Content-Disposition","attachment; filename=Travel_Report.csv"); self.end_headers(); self.wfile.write(data); return
        if parsed.path == "/debug-supabase":
            self.send_response(404); self.end_headers(); return
            _test = _supabase_set("test", [])
            _rd = _supabase_get("test")
            _html = "<h2>Supabase Debug</h2><p>Enabled: " + str(_supabase_enabled()) + "</p><p>URL: " + (SUPABASE_URL[:40] + "..." if SUPABASE_URL else "(empty)") + "</p><p>Key prefix: " + SUPABASE_KEY[:14] + "</p><p>Write test: " + str(_test) + "</p><p>Read test: " + str(_rd) + "</p><p>Last read error: " + SUPABASE_LAST_ERROR.get("read","") + "</p><p>Last write error: " + SUPABASE_LAST_ERROR.get("write","") + "</p><p><a href='/?tab=people'>Back</a></p>"
            self.send_response(200); self.send_header("Content-Type","text/html"); self.end_headers(); self.wfile.write(_html.encode()); return
        emps_g = load_json("employees.json",EMP_DEFAULT); me_g = check_token(parse_cookies(self).get("session",""), emps_g)
        html = render(load_json("travel_requests.json",REQ_DEFAULT), emps_g, qv("q"), qv("tab") or "request", me_g, qv("month"), qv("dept"), qv("type"), qv("status"), qv("agency"), load_json("agency_contacts.json", AGENCY_DEFAULT))
        self.send_response(200); self.send_header("Content-Type","text/html"); self.end_headers(); self.wfile.write(html.encode())
    def do_POST(self):
        if self.path == "/login":
            ln0=int(self.headers.get("Content-Length",0)); data0=parse_qs(self.rfile.read(ln0).decode())
            code=(data0.get("emp_code",[""])[0] or "").strip().upper(); pin=(data0.get("pin",[""])[0] or "").strip()
            emps0=load_json("employees.json",EMP_DEFAULT)
            ok=False
            if code==TRAVEL_DESK_CODE and pin==TRAVEL_DESK_PIN: ok=True
            else:
                for e in emps0:
                    if e.get("emp_code","").strip().upper()==code and get_pin(e)==pin: ok=True; break
            if ok:
                tok=make_token(code, pin)
                self.send_response(303); self.send_header("Location","/?tab=request"); self.send_header("Set-Cookie","session="+urllib.parse.quote(tok)+"; Path=/; HttpOnly; Max-Age=2592000; SameSite=Lax"); self.end_headers(); return
            self.send_response(303); self.send_header("Location","/login?err=1"); self.end_headers(); return
        if self.path == "/change-pin":
            ln1=int(self.headers.get("Content-Length",0)); d1=parse_qs(self.rfile.read(ln1).decode())
            old_pin=(d1.get("old_pin",[""])[0] or "").strip(); new_pin=(d1.get("new_pin",[""])[0] or "").strip(); conf=(d1.get("confirm_pin",[""])[0] or "").strip()
            _emps_c=load_json("employees.json",EMP_DEFAULT); _me_c=check_token(parse_cookies(self).get("session",""), _emps_c)
            if not _me_c:
                self.send_response(303); self.send_header("Location","/login"); self.end_headers(); return
            # Validate
            _cur = TRAVEL_DESK_PIN if _me_c.get("emp_code")==TRAVEL_DESK_CODE else get_pin(_me_c)
            if old_pin!=str(_cur) or len(new_pin)!=4 or not new_pin.isdigit() or new_pin!=conf:
                self.send_response(303); self.send_header("Location","/change-pin?err=1"); self.end_headers(); return
            if _me_c.get("emp_code")==TRAVEL_DESK_CODE:
                _save_td_pin(new_pin)
            else:
                for e in _emps_c:
                    if e.get("emp_code")==_me_c.get("emp_code"): e["pin"]=new_pin
                save_json("employees.json", _emps_c)
            # Force re-login with new PIN
            self.send_response(303); self.send_header("Location","/login?changed=1"); self.send_header("Set-Cookie","session=; Path=/; Max-Age=0"); self.end_headers(); return
        if self.path == "/logout":
            self.send_response(303); self.send_header("Location","/login"); self.send_header("Set-Cookie","session=; Path=/; Max-Age=0"); self.end_headers(); return
        _emps_chk=load_json("employees.json",EMP_DEFAULT); _me_chk=check_token(parse_cookies(self).get("session",""), _emps_chk)
        if not _me_chk:
            self.send_response(303); self.send_header("Location","/login"); self.end_headers(); return
        self._me=_me_chk

        # File upload
        if self.path=="/restore_backup":
            try:
                _ln=int(self.headers.get("Content-Length",0)); _raw=self.rfile.read(_ln); _ct=self.headers.get("Content-Type",""); _m=re.search(r"boundary=([^;]+)", _ct); _txt=""
                if _m:
                    _bnd=_m.group(1).strip().strip('"').encode(); _parts=_raw.split(b"--"+_bnd)
                    for _part in _parts:
                        if b"Content-Disposition" in _part and b"filename=" in _part:
                            _idx=_part.find(b"\r\n\r\n")
                            if _idx!=-1:
                                _body=_part[_idx+4:]
                                if _body.endswith(b"\r\n"): _body=_body[:-2]
                                _txt=_body.decode("utf-8-sig", errors="ignore"); break
                if _txt:
                    _d=json.loads(_txt)
                    if isinstance(_d, dict):
                        if isinstance(_d.get("employees"), list): save_json("employees.json", _d["employees"])
                        if isinstance(_d.get("requests"), list): save_json("travel_requests.json", _d["requests"])
                        if isinstance(_d.get("agencies"), list): save_json("agency_contacts.json", _d["agencies"])
            except Exception as e: print("Restore failed", e, flush=True)
            self.send_response(303); self.send_header("Location","/?tab=people#people-list"); self.end_headers(); return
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
                print("Upload failed", e, flush=True)
            self.send_response(303); self.send_header("Location","/?tab=people#people-list"); self.end_headers(); return
        print("POST received:", self.path, flush=True)
        ln=int(self.headers.get("Content-Length",0)); data=parse_qs(self.rfile.read(ln).decode())
        def v(k): return data.get(k,[""])[0]
        reqs=load_json("travel_requests.json",REQ_DEFAULT); emps=load_json("employees.json",EMP_DEFAULT)
        if self.path=="/add":
            emp=v("emp").split("|")
            _me2=getattr(self,"_me",None)
            if _me2 and _me2.get("role")!="Travel Desk":
                emp=[_me2["name"], _me2.get("dept","")]
            # Enforce Reporting Manager: ignore submitted hod if requestor has a manager set
            _req_emp = next((e for e in emps if e.get("name","")==emp[0]), None)
            _hod_val = v("hod")
            if _req_emp and (_req_emp.get("manager_code") or _req_emp.get("manager")):
                _m = next((e for e in emps if e.get("emp_code","")==_req_emp.get("manager_code","")), None) if _req_emp.get("manager_code") else None
                if not _m:
                    _m = next((e for e in emps if e.get("name","")==_req_emp.get("manager","")), None)
                if _m: _hod_val = _m["name"]+" - "+_m.get("dept","")
                elif _req_emp.get("manager"): _hod_val = _req_emp.get("manager")
            if not v("purpose").strip():
                self.send_response(302); self.send_header("Location","/?tab=request&who="+urllib.parse.quote(who)+"&err=Purpose+is+mandatory"); self.end_headers(); return
            new_r={"id":int(time.time()*1000),"name":emp[0],"dept":emp[1] if len(emp)>1 else "","hod":_hod_val,"type":v("type"),"from_city":v("from_city"),"to_city":v("to_city"),"date":v("date"),"return_date":v("return_date"),"time":v("time"),"pickup":v("pickup"),"drop":v("drop"),"pax":v("pax") or 1,"purpose":v("purpose"),"status":"Pending HOD Approval","ref":"","agency":(v("agency") if v("agency") not in ("", "Select Agency") else ""),"pref_flight":v("pref_flight"),"pref_hotel":v("pref_hotel")}
            reqs.insert(0,new_r)
            try: notify_for("new", new_r, emps)
            except Exception as _e: print("notify new failed", _e, flush=True)
        elif self.path=="/add_emp":
            _me3=getattr(self,"_me",None)
            if not _me3 or _me3.get("role")!="Travel Desk":
                self.send_response(303); self.send_header("Location","/"); self.end_headers(); return
            _pin=v("pin").strip() or default_pin(v("emp_code"))
            emps.append({"name":v("name"),"emp_code":v("emp_code"),"dept":v("dept"),"role":v("role") or "Requestor","email":v("email"),"phone":v("phone"),"manager":v("manager"),"manager_code":v("manager_code"),"pin":_pin})
        elif self.path=="/del_emp":
            _me4=getattr(self,"_me",None)
            if not _me4 or _me4.get("role")!="Travel Desk":
                self.send_response(303); self.send_header("Location","/"); self.end_headers(); return
            emps=[e for e in emps if e["name"]!=v("name")]
        elif self.path=="/add_agency":
            ags=load_json("agency_contacts.json", AGENCY_DEFAULT)
            if v("name") and not any(a.get("name")==v("name") for a in ags):
                ags.append({"name":v("name"),"service":v("service"),"email":v("email"),"phone":v("phone"),"contact":v("contact"),"notes":v("notes")})
            save_json("agency_contacts.json", ags)
            self.send_response(303); self.send_header("Location","/?tab=agency#agency-list"); self.end_headers(); return
        elif self.path=="/del_agency":
            ags=[a for a in load_json("agency_contacts.json", AGENCY_DEFAULT) if a.get("name")!=v("name")]
            save_json("agency_contacts.json", ags)
            self.send_response(303); self.send_header("Location","/?tab=agency#agency-list"); self.end_headers(); return
        elif self.path=="/save_agency":
            ags=load_json("agency_contacts.json", AGENCY_DEFAULT)
            for ag in ags:
                if ag.get("name")==v("name"):
                    ag["email"]=v("email"); ag["phone"]=v("phone"); ag["contact"]=v("contact"); ag["notes"]=v("notes"); ag["service"]=v("service") or ag.get("service","")
            save_json("agency_contacts.json", ags)
            # also persist via emps save below will run; redirect to agency tab
            self.send_response(303); self.send_header("Location","/?tab=agency#agency-list"); self.end_headers(); return
        elif self.path=="/reset_pin":
            _me5=getattr(self,'_me',None)
            if not _me5 or _me5.get('role')!='Travel Desk':
                self.send_response(303); self.send_header('Location','/'); self.end_headers(); return
            for e in emps:
                if e.get('emp_code')==v('emp_code'): e['pin']=v('pin').strip() or default_pin(e.get('emp_code',''))
            save_json('employees.json',emps); self.send_response(303); self.send_header('Location','/?tab=people#people-list'); self.end_headers(); return
        else:
            _me6=getattr(self,'_me',None)
            if self.path in ('/approve_hod','/approve','/reject','/book','/complete') and _me6 and _me6.get('role') not in ('Travel Desk','Approver','Senior Approver','Both'):
                self.send_response(303); self.send_header('Location','/'); self.end_headers(); return
            rid=int(v("id") or 0)
            for r in reqs:
                if r["id"]==rid:
                    if self.path=="/approve_hod": r["status"]="Pending Travel Desk Approval"
                    elif self.path=="/approve": r["status"]="Forwarded to "+(r.get("agency") or "Agency") if r["type"]=="Cab" else "Approved - Book by Me"
                    elif self.path=="/reject": r["status"]="Rejected"
                    elif self.path=="/book": r["status"]="Booked"; r["ref"]=v("ref")
                    elif self.path=="/complete": r["status"]="Completed"
        # --- Email notification for status change ---
        try:
            if self.path in ("/approve_hod","/approve","/reject","/book","/complete"):
                _rid2 = int(v("id") or 0)
                _r2 = next((x for x in reqs if x.get("id")==_rid2), None)
                if _r2:
                    if self.path=="/approve_hod": notify_for("hod_approved", _r2, emps)
                    elif self.path=="/approve":
                        if str(_r2.get("status","")).startswith("Forwarded to"): notify_for("forwarded", _r2, emps)
                        else: notify_for("book_by_me", _r2, emps)
                    elif self.path=="/reject": notify_for("rejected", _r2, emps)
                    elif self.path=="/book": notify_for("booked", _r2, emps)
        except Exception as _e2: print("notify status failed", _e2, flush=True)
        save_json("travel_requests.json",reqs); save_json("employees.json",emps)
        _target = "/?tab=request"
        if self.path in ("/add_emp","/del_emp"): _target = "/?tab=people#people-list"
        elif self.path == "/add": _target = "/?tab=approvals#req-"+str(new_r["id"]) if self.path=="/add" and 'new_r' in locals() else "/?tab=approvals"
        elif self.path in ("/approve_hod","/approve","/reject","/book","/complete"): _target = "/?tab=approvals#req-"+str(v("id") or 0)
        self.send_response(303); self.send_header("Location",_target); self.end_headers()
    def log_message(self,*a): pass

if __name__=="__main__":
    print("Ascend Travel Portal running - http://127.0.0.1:5000", flush=True)
    port=int(os.environ.get("PORT","5000"))
    HTTPServer(("0.0.0.0",port),H).serve_forever()
