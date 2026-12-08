from flask import Flask, render_template, request, jsonify, send_file
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime, date, timedelta
from io import BytesIO
from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage
from reportlab.lib.styles import getSampleStyleSheet
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os, json, csv, smtplib, secrets
from email.message import EmailMessage
from functools import wraps
from flask import session, redirect, url_for

app = Flask(__name__)
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///exam_generator.db"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.secret_key=os.environ.get("EXAMFLOW_SECRET_KEY", "change-this-secret-key-before-deployment")
app.config["ADMIN_USERNAME"]=os.environ.get("EXAMFLOW_ADMIN_USER", "admin")
app.config["ADMIN_PASSWORD"]=os.environ.get("EXAMFLOW_ADMIN_PASSWORD", "ExamFlow@123")
db = SQLAlchemy(app)

class Department(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), unique=True, nullable=False)

class StudentGroup(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    department_id = db.Column(db.Integer, db.ForeignKey("department.id"), nullable=False)
    year = db.Column(db.String(30), nullable=False)
    semester = db.Column(db.String(30), nullable=False)
    label = db.Column(db.String(120), nullable=False)
    students = db.Column(db.Integer, default=0)
    department = db.relationship("Department")

class Subject(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    group_id = db.Column(db.Integer, db.ForeignKey("student_group.id"), nullable=False)
    code = db.Column(db.String(40), nullable=False)
    name = db.Column(db.String(160), nullable=False)
    kind = db.Column(db.String(30), default="Theory")
    duration = db.Column(db.Integer, default=180)
    group = db.relationship("StudentGroup")

class Holiday(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    day = db.Column(db.String(10), unique=True, nullable=False)
    name = db.Column(db.String(120), nullable=False)

class TimetableEntry(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    exam_name = db.Column(db.String(120), nullable=False)
    day = db.Column(db.String(10), nullable=False)
    start = db.Column(db.String(5), nullable=False)
    end = db.Column(db.String(5), nullable=False)
    subject_id = db.Column(db.Integer, db.ForeignKey("subject.id"), nullable=False)
    group_id = db.Column(db.Integer, db.ForeignKey("student_group.id"), nullable=False)
    subject = db.relationship("Subject")
    group = db.relationship("StudentGroup")

class Hall(db.Model):
    id=db.Column(db.Integer, primary_key=True)
    name=db.Column(db.String(80), unique=True, nullable=False)
    capacity=db.Column(db.Integer, nullable=False, default=60)

class HallAssignment(db.Model):
    id=db.Column(db.Integer, primary_key=True)
    entry_id=db.Column(db.Integer, db.ForeignKey("timetable_entry.id", ondelete="CASCADE"), unique=True, nullable=False)
    hall_id=db.Column(db.Integer, db.ForeignKey("hall.id"), nullable=False)
    entry=db.relationship("TimetableEntry")
    hall=db.relationship("Hall")

with app.app_context():
    db.create_all()
    # Populate the reference VVIT B.Tech I Semester makeup-exam subjects on a fresh database.
    if Department.query.count()==0:
        ref={
          "CSM (CSE-AIML)": [("MATL201","Complex Variables and Linear Algebra"),("CSEL202","Object-Oriented Programming in Java"),("CSEL206","Database Management Systems"),("CSEL203","Data Structures and Algorithms"),("CSEL204","Computer Organization and Architecture"),("CSEL207","Software Engineering")],
          "CAI (CSE-AI)": [("MATL201","Complex Variables and Linear Algebra"),("CSEL202","Object-Oriented Programming in Java"),("CSEL206","Database Management Systems"),("CSEL203","Data Structures and Algorithms"),("CSEL204","Computer Organization and Architecture"),("CSEL207","Software Engineering")],
          "CAD (CSE-AI & DS)": [("MATL201","Complex Variables and Linear Algebra"),("CSEL202","Object-Oriented Programming in Java"),("CSEL201","Discrete Mathematical Structures"),("CSEL203","Data Structures and Algorithms"),("CSEL204","Computer Organization and Architecture"),("HSML103","Universal Human Values"),("CSEL207","Software Engineering")],
          "CIC (CSE-CYB.SEC)": [("MATL201","Complex Variables and Linear Algebra"),("CSEL202","Object-Oriented Programming in Java"),("CSEL201","Discrete Mathematical Structures"),("CSEL203","Data Structures and Algorithms"),("CSEL204","Computer Organization and Architecture"),("HSML103","Universal Human Values"),("CSEL207","Software Engineering")],
          "CIV": [("MATL201","Complex Variables and Linear Algebra"),("CIVL201","Surveying and Remote Sensing"),("CSEL102","Programming in Python"),("CIVL203","Engineering Geology"),("MECL202","Mechanics of Solids"),("HSML103","Universal Human Values"),("CIVL204","Fluid Mechanics and Hydraulic Machines")],
          "CSE": [("MATL201","Complex Variables and Linear Algebra"),("CSEL202","Object-Oriented Programming in Java"),("CSEL201","Discrete Mathematical Structures"),("CSEL203","Data Structures and Algorithms"),("CSEL204","Computer Organization and Architecture"),("HSML103","Universal Human Values"),("CSEL207","Software Engineering")],
          "ECE": [("MATL201","Complex Variables and Linear Algebra"),("CSEL202","Object-Oriented Programming in Java"),("ECEL201","Electronic Devices and Circuits"),("ECEL202","Signals and Systems"),("ECEL207","Control Systems"),("HSML103","Universal Human Values"),("ECEL203","Digital Electronics")],
          "EEE": [("MATL201","Complex Variables and Linear Algebra"),("CSEL202","Object-Oriented Programming in Java"),("ECEL207","Analog Electronic Circuits"),("EEEL202","Engineering Electromagnetics"),("EEEL201","Circuit Theory and Analysis"),("HSML103","Universal Human Values"),("EEEL203","DC Machines and Transformers")],
          "MEC": [("MATL201","Complex Variables and Linear Algebra"),("MECL201","Engineering Thermodynamics"),("CSEL102","Programming in Python"),("MECL203","Materials Science and Engineering"),("MECL202","Mechanics of Solids"),("HSML201","Principles of Economics")]
        }
        for dept_name,items in ref.items():
            d=Department(name=dept_name); db.session.add(d); db.session.flush()
            g=StudentGroup(department_id=d.id,year="1st Year",semester="Semester 1",label=f"{dept_name.split()[0]} · B.Tech I Semester",students=60); db.session.add(g); db.session.flush()
            for code,name in items:
                duration=180
                db.session.add(Subject(group_id=g.id,code=code,name=name,kind="Theory",duration=duration))
        db.session.commit()

def payload():
    return request.get_json(silent=True) or request.form


@app.before_request
def require_login():
    if request.endpoint in ("login", "static"):
        return
    if not session.get("logged_in"):
        return redirect(url_for("login"))

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method=="POST":
        user=request.form.get("username","")
        password=request.form.get("password","")
        if secrets.compare_digest(user,app.config["ADMIN_USERNAME"]) and secrets.compare_digest(password,app.config["ADMIN_PASSWORD"]):
            session.clear(); session["logged_in"]=True
            return redirect(url_for("index"))
        return render_template("login.html",error="Incorrect username or password")
    return render_template("login.html")

@app.get("/logout")
def logout():
    session.clear(); return redirect(url_for("login"))

@app.get("/api/halls")
def halls_data():
    return jsonify([{"id":h.id,"name":h.name,"capacity":h.capacity} for h in Hall.query.order_by(Hall.name)])

@app.post("/api/halls")
def add_hall():
    p=payload()
    try:
        name=(p.get("name") or "").strip(); cap=int(p.get("capacity",0))
        if not name or cap<1: return jsonify(error="Enter a hall name and positive capacity."),400
        if Hall.query.filter_by(name=name).first(): return jsonify(error="Hall already exists."),400
        h=Hall(name=name,capacity=cap); db.session.add(h); db.session.commit(); return jsonify(id=h.id)
    except Exception: return jsonify(error="Invalid hall details."),400

@app.delete("/api/halls/<int:hall_id>")
def delete_hall(hall_id):
    h=db.session.get(Hall,hall_id)
    if not h:return jsonify(error="Hall not found."),404
    if HallAssignment.query.filter_by(hall_id=hall_id).first():return jsonify(error="Hall is assigned to a timetable entry; remove or change the assignment first."),409
    db.session.delete(h);db.session.commit();return jsonify(ok=True)

@app.patch("/api/entries/<int:entry_id>")
def edit_entry(entry_id):
    e=db.session.get(TimetableEntry,entry_id)
    if not e:return jsonify(error="Timetable entry not found."),404
    p=payload(); day=p.get("day",e.day); start_t=p.get("start",e.start); end_t=p.get("end",e.end)
    try:
        datetime.strptime(day,"%Y-%m-%d")
        if mins(end_t)<=mins(start_t):return jsonify(error="End time must be after start time."),400
        # Student-group overlap check (not just identical slot)
        for other in TimetableEntry.query.filter(TimetableEntry.id!=e.id,TimetableEntry.group_id==e.group_id,TimetableEntry.day==day).all():
            if mins(start_t)<mins(other.end) and mins(end_t)>mins(other.start):return jsonify(error="This edit creates a student-group time clash."),409
        hall_id=p.get("hall_id")
        if hall_id:
            hall=db.session.get(Hall,int(hall_id))
            if not hall:return jsonify(error="Selected hall does not exist."),400
            if e.group.students>hall.capacity:return jsonify(error=f"Hall capacity ({hall.capacity}) is below group size ({e.group.students})."),409
            for a in HallAssignment.query.filter_by(hall_id=hall.id).all():
                other=a.entry
                if other.id!=e.id and other.day==day and mins(start_t)<mins(other.end) and mins(end_t)>mins(other.start):return jsonify(error="This hall is already occupied during that time."),409
            a=HallAssignment.query.filter_by(entry_id=e.id).first()
            if a:a.hall_id=hall.id
            else:db.session.add(HallAssignment(entry_id=e.id,hall_id=hall.id))
        e.day=day;e.start=start_t;e.end=end_t;db.session.commit();return jsonify(ok=True)
    except Exception:db.session.rollback();return jsonify(error="Invalid date, time, or hall."),400

@app.post("/api/import/subjects")
def import_subjects():
    f=request.files.get("file")
    if not f:return jsonify(error="Choose an .xlsx file."),400
    try:
        wb=__import__("openpyxl").load_workbook(f,read_only=True,data_only=True); ws=wb.active
        rows=list(ws.iter_rows(values_only=True)); headers=[str(x or "").strip().lower() for x in rows[0]]
        def col(*names):
            for n in names:
                if n in headers:return headers.index(n)
            return None
        ci=col("department","department name"); gi=col("group","group label"); ni=col("subject","subject name","name"); codei=col("code","subject code"); di=col("duration","duration (minutes)")
        if None in (ci,gi,ni,codei):return jsonify(error="Excel header row must include Department, Group, Subject, Code; Duration is optional."),400
        count=0
        for row in rows[1:]:
            if not row or len(row)<=max(ci,gi,ni,codei):continue
            dep=str(row[ci] or "").strip(); group=str(row[gi] or "").strip(); name=str(row[ni] or "").strip(); code=str(row[codei] or "").strip()
            if not all((dep,group,name,code)):continue
            d=Department.query.filter_by(name=dep).first(); g=StudentGroup.query.filter_by(label=group).first()
            if not d or not g or g.department_id!=d.id:continue
            if Subject.query.filter_by(group_id=g.id,code=code).first():continue
            duration=int(row[di] or 180) if di is not None and len(row)>di else 180
            db.session.add(Subject(group_id=g.id,name=name,code=code,duration=duration,kind="Theory"));count+=1
        db.session.commit();return jsonify(ok=True,imported=count)
    except Exception:db.session.rollback();return jsonify(error="Could not read this workbook. Use a valid .xlsx file."),400

@app.post("/api/email-notify")
def email_notify():
    # SMTP settings are deliberately supplied through environment variables, never stored in the database.
    host=os.environ.get("EXAMFLOW_SMTP_HOST"); user=os.environ.get("EXAMFLOW_SMTP_USER"); password=os.environ.get("EXAMFLOW_SMTP_PASSWORD"); sender=os.environ.get("EXAMFLOW_SMTP_FROM",user or "")
    if not all((host,user,password,sender)):return jsonify(error="Configure EXAMFLOW_SMTP_HOST, SMTP_USER, SMTP_PASSWORD and SMTP_FROM environment variables first."),400
    p=payload(); recipient=(p.get("recipient") or "").strip()
    if not recipient:return jsonify(error="Enter recipient email address."),400
    msg=EmailMessage();msg["Subject"]=(p.get("subject") or "Examination timetable");msg["From"]=sender;msg["To"]=recipient;msg.set_content(p.get("message") or "The examination timetable is available in ExamFlow.")
    try:
        with smtplib.SMTP(host,int(os.environ.get("EXAMFLOW_SMTP_PORT","587")),timeout=20) as smtp:
            smtp.starttls();smtp.login(user,password);smtp.send_message(msg)
        return jsonify(ok=True,message="Notification email sent.")
    except Exception:return jsonify(error="Email delivery failed. Check SMTP settings and provider security requirements."),502

@app.get("/download/subject-template")
def subject_template():
    wb=Workbook();ws=wb.active;ws.title="Subjects";ws.append(["Department","Group","Subject","Code","Duration"]);ws.append(["CSE","CSE · B.Tech I Semester","Data Structures","CSEL203",180])
    buf=BytesIO();wb.save(buf);buf.seek(0);return send_file(buf,as_attachment=True,download_name="examflow_subject_import_template.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/")
def index():
    return render_template("index.html")

@app.get("/api/overview")
def overview():
    return jsonify({
        "departments": Department.query.count(),
        "groups": StudentGroup.query.count(),
        "subjects": Subject.query.count(),
        "holidays": Holiday.query.count(),
        "scheduled": TimetableEntry.query.count()
    })

@app.get("/api/data")
def data():
    return jsonify({
        "departments":[{"id":d.id,"name":d.name} for d in Department.query.order_by(Department.name)],
        "groups":[{"id":g.id,"label":g.label,"department":g.department.name,"department_id":g.department_id,"year":g.year,"semester":g.semester,"students":g.students} for g in StudentGroup.query.all()],
        "subjects":[{"id":s.id,"code":s.code,"name":s.name,"kind":s.kind,"duration":s.duration,"group_id":s.group_id,"group":s.group.label,"department":s.group.department.name} for s in Subject.query.all()],
        "holidays":[{"id":h.id,"day":h.day,"name":h.name} for h in Holiday.query.order_by(Holiday.day)],
        "entries":[{"id":e.id,"exam_name":e.exam_name,"day":e.day,"start":e.start,"end":e.end,"subject":e.subject.name,"code":e.subject.code,"group":e.group.label,"department":e.group.department.name,"year":e.group.year,"semester":e.group.semester,"hall":(HallAssignment.query.filter_by(entry_id=e.id).first().hall.name if HallAssignment.query.filter_by(entry_id=e.id).first() else "")} for e in TimetableEntry.query.order_by(TimetableEntry.day,TimetableEntry.start)]
    })

@app.post("/api/departments")
def add_department():
    p=payload(); name=(p.get("name") or "").strip()
    if not name: return jsonify(error="Department name is required"),400
    if Department.query.filter_by(name=name).first(): return jsonify(error="Department already exists"),400
    d=Department(name=name); db.session.add(d); db.session.commit()
    return jsonify(id=d.id,name=d.name)

@app.post("/api/groups")
def add_group():
    p=payload()
    try:
        g=StudentGroup(department_id=int(p["department_id"]),year=p["year"],semester=p["semester"],label=p["label"].strip(),students=int(p.get("students",0)))
        db.session.add(g); db.session.commit()
        return jsonify(id=g.id)
    except Exception as e: return jsonify(error="Please provide valid group details and an existing department."),400

@app.post("/api/subjects")
def add_subject():
    p=payload()
    try:
        s=Subject(group_id=int(p["group_id"]),code=p["code"].strip(),name=p["name"].strip(),kind=p.get("kind","Theory"),duration=int(p.get("duration",180)))
        if not s.code or not s.name: return jsonify(error="Subject code and name are required"),400
        db.session.add(s); db.session.commit()
        return jsonify(id=s.id)
    except Exception: return jsonify(error="Please provide valid subject details."),400

@app.post("/api/holidays")
def add_holiday():
    p=payload(); day=p.get("day"); name=(p.get("name") or "Holiday").strip()
    try: datetime.strptime(day,"%Y-%m-%d")
    except: return jsonify(error="Select a valid date"),400
    if Holiday.query.filter_by(day=day).first(): return jsonify(error="A holiday already exists on this date"),400
    h=Holiday(day=day,name=name); db.session.add(h); db.session.commit()
    return jsonify(id=h.id)

@app.delete("/api/<kind>/<int:item_id>")
def delete_item(kind,item_id):
    model={"department":Department,"group":StudentGroup,"subject":Subject,"holiday":Holiday,"entry":TimetableEntry}.get(kind)
    if not model: return jsonify(error="Unknown item"),404
    item=db.session.get(model,item_id)
    if not item: return jsonify(error="Item not found"),404
    try:
        if kind=="entry": HallAssignment.query.filter_by(entry_id=item_id).delete()
        db.session.delete(item); db.session.commit(); return jsonify(ok=True)
    except Exception:
        db.session.rollback(); return jsonify(error="Cannot delete this item while it is being used. Delete related records first."),400

def mins(t):
    h,m=map(int,t.split(":")); return h*60+m
def hhmm(n): return f"{n//60:02d}:{n%60:02d}"

@app.post("/api/generate")
def generate():
    p=payload()
    try:
        exam=(p.get("exam_name") or "Examination").strip()
        start=date.fromisoformat(p["start_date"]); end=date.fromisoformat(p["end_date"])
        sessions=p.get("sessions",[])
        if not sessions: return jsonify(error="Add at least one examination session."),400
        sessions=sorted(sessions,key=lambda x:mins(x["start"]))
        for s in sessions:
            if mins(s["end"])<=mins(s["start"]): return jsonify(error="Each session end time must be after its start time."),400
        if end<start: return jsonify(error="End date must be on or after start date."),400
        allowed=p.get("days",["Mon","Tue","Wed","Thu","Fri","Sat"])
        holidays={h.day for h in Holiday.query.all()}
        dates=[]; cur=start
        while cur<=end:
            if cur.strftime("%a") in allowed and cur.isoformat() not in holidays: dates.append(cur)
            cur+=timedelta(days=1)
        if p.get("alternate_days"):
            dates=dates[::2]
        groups=StudentGroup.query.all()
        group_ids={g.id for g in groups}
        subjects=Subject.query.filter(Subject.group_id.in_(group_ids)).all() if group_ids else []
        if not subjects: return jsonify(error="Add student groups and subjects before generating a timetable."),400
        # Greedy constraint scheduling: group-specific subjects can share a slot; no group can have two exams in one slot.
        slots=[(d.isoformat(),s["start"],s["end"]) for d in dates for s in sessions]
        if not slots: return jsonify(error="No available examination dates. Check holidays and selected working days."),400
        # prioritize longest durations first; only assign a subject to a slot that can contain its duration
        subjects=sorted(subjects,key=lambda x:(-x.duration,x.group_id,x.id))
        assignments=[]; used_by_group={g.id:set() for g in groups}
        group_slot_counts={g.id:{} for g in groups}
        for sub in subjects:
            placed=False
            for day,st,en in slots:
                slot_key=(day,st,en)
                if slot_key in used_by_group[sub.group_id]: continue
                if mins(en)-mins(st)<sub.duration: continue
                # spread group exams: choose earliest available slot; each group only one exam per slot
                assignments.append((sub,day,st,hhmm(mins(st)+sub.duration)))
                used_by_group[sub.group_id].add(slot_key)
                group_slot_counts[sub.group_id][day]=group_slot_counts[sub.group_id].get(day,0)+1
                placed=True; break
            if not placed:
                return jsonify(error=f"Not enough valid sessions for all subjects. Could not schedule {sub.code} – {sub.name} ({sub.group.label}). Add dates/sessions or increase session duration."),409
        HallAssignment.query.delete(); TimetableEntry.query.delete()
        for sub,day,st,en in assignments:
            db.session.add(TimetableEntry(exam_name=exam,day=day,start=st,end=en,subject_id=sub.id,group_id=sub.group_id))
        db.session.commit()
        halls=Hall.query.order_by(Hall.capacity).all()
        if halls:
            occupied={h.id:[] for h in halls}
            for ent in TimetableEntry.query.order_by(TimetableEntry.day,TimetableEntry.start).all():
                chosen=next((h for h in halls if h.capacity>=ent.group.students and all(not (o.day==ent.day and mins(ent.start)<mins(o.end) and mins(ent.end)>mins(o.start)) for o in occupied[h.id])),None)
                if chosen:
                    db.session.add(HallAssignment(entry_id=ent.id,hall_id=chosen.id));occupied[chosen.id].append(ent)
            db.session.commit()
        return jsonify(ok=True,count=len(assignments),message=f"Successfully scheduled {len(assignments)} examinations.")
    except (KeyError,ValueError,TypeError):
        return jsonify(error="Check the examination name, dates, and session details."),400

@app.delete("/api/entries")
def clear_entries():
    HallAssignment.query.delete(); TimetableEntry.query.delete(); db.session.commit(); return jsonify(ok=True)


@app.post("/api/settings/logo")
def upload_college_logo():
    file=request.files.get("logo")
    if not file or not file.filename:
        return jsonify(error="Choose a logo image first."),400
    ext=os.path.splitext(file.filename)[1].lower()
    if ext not in {".png",".jpg",".jpeg",".webp"}:
        return jsonify(error="Upload a PNG, JPG, or WEBP image."),400
    upload_dir=os.path.join(app.static_folder,"uploads")
    os.makedirs(upload_dir,exist_ok=True)
    for old in os.listdir(upload_dir):
        if old.startswith("college_logo."):
            try: os.remove(os.path.join(upload_dir,old))
            except OSError: pass
    filename="college_logo"+ext
    file.save(os.path.join(upload_dir,filename))
    return jsonify(ok=True,url="/static/uploads/"+filename)

@app.get("/download/pdf")
def download_pdf():
    entries=TimetableEntry.query.order_by(TimetableEntry.day,TimetableEntry.start,TimetableEntry.group_id).all()
    buf=BytesIO()
    doc=SimpleDocTemplate(buf,pagesize=landscape(A4),rightMargin=28,leftMargin=28,topMargin=24,bottomMargin=24)
    styles=getSampleStyleSheet()
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.enums import TA_CENTER
    title=ParagraphStyle("CollegeTitle",parent=styles["Heading2"],alignment=TA_CENTER,fontName="Helvetica-Bold",fontSize=13,leading=16)
    sub=ParagraphStyle("CollegeSub",parent=styles["Normal"],alignment=TA_CENTER,fontName="Helvetica-Bold",fontSize=9,leading=12)
    cell=ParagraphStyle("Cell",parent=styles["Normal"],alignment=TA_CENTER,fontSize=6.5,leading=8)
    head=ParagraphStyle("Head",parent=styles["Normal"],alignment=TA_CENTER,fontName="Helvetica-Bold",fontSize=7,leading=9)
    story=[]
    logo_dir=os.path.join(app.static_folder,"uploads")
    logo_path=next((os.path.join(logo_dir,f) for f in os.listdir(logo_dir) if f.startswith("college_logo.")),None) if os.path.isdir(logo_dir) else None
    if logo_path:
        try: story.append(RLImage(logo_path,width=58,height=48))
        except Exception: pass
    story += [Paragraph("VASIREDDY VENKATADRI INTERNATIONAL TECHNOLOGICAL UNIVERSITY",title),Paragraph("Nambur-522508, Andhra Pradesh, India.",sub),Spacer(1,5),Paragraph("EXAMINATION TIME TABLE",title),Spacer(1,9)]
    slot_keys=sorted({(e.day,e.start,e.end) for e in entries})
    groups=sorted({(e.group_id,e.group.label,e.group.department.name) for e in entries},key=lambda x:(x[2],x[1]))
    rows=[[Paragraph("Branch / Group",head)]]
    for day,st,en in slot_keys:
        label=datetime.strptime(day,"%Y-%m-%d").strftime("%d-%m-%Y")
        rows[0].append(Paragraph(f"{label}<br/>({st})",head))
    lookup={(e.group_id,e.day,e.start,e.end):e for e in entries}
    for gid,label,dept in groups:
        row=[Paragraph(f"<b>{dept}</b><br/>{label}",cell)]
        for day,st,en in slot_keys:
            e=lookup.get((gid,day,st,en))
            row.append(Paragraph((f"{e.subject.name}<br/>({e.subject.code})" if e else "—"),cell))
        rows.append(row)
    if not entries: rows=[["No timetable generated"]]
    usable=landscape(A4)[0]-56
    widths=[85]+[(usable-85)/max(1,len(slot_keys))]*len(slot_keys)
    t=Table(rows,colWidths=widths,repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#D9D9D9")),("GRID",(0,0),(-1,-1),1,colors.black),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ALIGN",(0,0),(-1,-1),"CENTER"),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#E8E8E8")]),("FONTSIZE",(0,0),(-1,-1),7),("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
    story.append(t)
    story += [Spacer(1,18),Paragraph("Date: ____________________",styles["Normal"]),Spacer(1,8),Paragraph("CONTROLLER OF EXAMINATIONS",ParagraphStyle("Sign",parent=styles["Normal"],alignment=2,fontName="Helvetica-Bold",fontSize=9))]
    doc.build(story); buf.seek(0)
    return send_file(buf,as_attachment=True,download_name="examination_timetable.pdf",mimetype="application/pdf")

@app.get("/download/excel")
def download_excel():
    entries=TimetableEntry.query.order_by(TimetableEntry.day,TimetableEntry.start,TimetableEntry.group_id).all()
    wb=Workbook(); ws=wb.active; ws.title="Timetable"
    headers=["Date","Day","Session","Department","Group","Year","Semester","Subject","Subject Code","Type","Duration (min)","Hall"]
    ws.append(headers)
    for e in entries:
        ws.append([e.day,datetime.strptime(e.day,"%Y-%m-%d").strftime("%A"),f"{e.start} - {e.end}",e.group.department.name,e.group.label,e.group.year,e.group.semester,e.subject.name,e.subject.code,e.subject.kind,e.subject.duration,(HallAssignment.query.filter_by(entry_id=e.id).first().hall.name if HallAssignment.query.filter_by(entry_id=e.id).first() else "Unassigned")])
    for c in ws[1]:
        c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="172554"); c.alignment=Alignment(horizontal="center")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,12),32)
    buf=BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf,as_attachment=True,download_name="examination_timetable.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__=="__main__":
    app.run(debug=True)
