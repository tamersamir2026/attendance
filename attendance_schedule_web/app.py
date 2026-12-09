import os, io, re, json, calendar, secrets
from datetime import date, datetime, time, timedelta
from functools import wraps
from urllib.parse import urlparse
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, abort
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from flask_wtf.csrf import CSRFProtect
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.middleware.proxy_fix import ProxyFix
# Invitation tokens are generated with secrets and stored only as SHA-256 hashes.
from openpyxl import load_workbook, Workbook
from openpyxl.cell.cell import MergedCell
from copy import copy

app = Flask(__name__)
database_url=os.environ.get('DATABASE_URL','sqlite:///attendance_local.db').replace('postgres://','postgresql://',1)
if database_url.startswith('postgresql://'):database_url=database_url.replace('postgresql://','postgresql+psycopg://',1)
app.config.update(
    SECRET_KEY=os.environ.get('SECRET_KEY', 'dev-only-change-me'),
    SQLALCHEMY_DATABASE_URI=database_url,
    SQLALCHEMY_TRACK_MODIFICATIONS=False,
    SQLALCHEMY_ENGINE_OPTIONS={'pool_pre_ping':True,'pool_recycle':300,'pool_size':3,'max_overflow':2},
    MAX_CONTENT_LENGTH=int(os.environ.get('MAX_CONTENT_LENGTH', 15*1024*1024)),
    SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE='Lax', SESSION_COOKIE_SECURE=bool(os.environ.get('RENDER')),
)
app.wsgi_app=ProxyFix(app.wsgi_app,x_for=1,x_proto=1,x_host=1)
if app.config['SECRET_KEY'] == 'dev-only-change-me' and os.environ.get('RENDER'):
    raise RuntimeError('Set a strong SECRET_KEY in Render environment variables')
db=SQLAlchemy(app); csrf=CSRFProtect(app); login=LoginManager(app); login.login_view='login'
AR_WEEKDAYS=['الإثنين','الثلاثاء','الأربعاء','الخميس','الجمعة','السبت','الأحد']
EN_MONTHS=list(calendar.month_name)[1:]
DIGITS=str.maketrans('٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹','01234567890123456789')
AM=r'(?:am|a\.m\.?|ص(?![\u0600-\u06FF])|صباح)'; PM=r'(?:pm|p\.m\.?|م(?![\u0600-\u06FF])|مساء)'

class User(UserMixin, db.Model):
    id=db.Column(db.Integer,primary_key=True); email=db.Column(db.String(255),unique=True,nullable=False,index=True)
    password_hash=db.Column(db.String(255),nullable=False); role=db.Column(db.String(16),nullable=False,default='viewer')
    active=db.Column(db.Boolean,default=True,nullable=False); created_at=db.Column(db.DateTime,default=datetime.utcnow)
    def set_password(self,p): self.password_hash=generate_password_hash(p)
    def check_password(self,p): return check_password_hash(self.password_hash,p)
    @property
    def is_active(self): return bool(self.active)
class Setting(db.Model):
    key=db.Column(db.String(80),primary_key=True); value=db.Column(db.LargeBinary,nullable=True); text_value=db.Column(db.Text,nullable=True)
class Employee(db.Model):
    id=db.Column(db.Integer,primary_key=True); name=db.Column(db.String(255),unique=True,nullable=False,index=True); sort_order=db.Column(db.Integer,default=0)
class AttendanceDay(db.Model):
    id=db.Column(db.Integer,primary_key=True); employee_id=db.Column(db.Integer,db.ForeignKey('employee.id'),nullable=False,index=True)
    work_date=db.Column(db.Date,nullable=False,index=True); attendance=db.Column(db.Text); departure=db.Column(db.Text); notes=db.Column(db.Text)
    version=db.Column(db.Integer,default=1,nullable=False); updated_at=db.Column(db.DateTime,default=datetime.utcnow,onupdate=datetime.utcnow)
    updated_by=db.Column(db.Integer,db.ForeignKey('user.id')); employee=db.relationship('Employee')
    __table_args__=(db.UniqueConstraint('employee_id','work_date',name='uq_employee_day'),)
class Audit(db.Model):
    id=db.Column(db.Integer,primary_key=True); user_id=db.Column(db.Integer,db.ForeignKey('user.id')); action=db.Column(db.String(80),nullable=False)
    details=db.Column(db.Text); created_at=db.Column(db.DateTime,default=datetime.utcnow)
class Invite(db.Model):
    id=db.Column(db.Integer,primary_key=True); email=db.Column(db.String(255),nullable=False); role=db.Column(db.String(16),nullable=False)
    token_hash=db.Column(db.String(64),nullable=False,unique=True); expires_at=db.Column(db.DateTime,nullable=False); used_at=db.Column(db.DateTime)
    created_by=db.Column(db.Integer,db.ForeignKey('user.id'))

@login.user_loader
def load_user(uid):
    user=db.session.get(User,int(uid))
    return user if user and user.active else None

def audit(action,details=''):
    if current_user.is_authenticated:
        db.session.add(Audit(user_id=current_user.id,action=action,details=details[:2000]))

def role_required(*roles):
    def deco(fn):
        @wraps(fn)
        def wrapped(*a,**kw):
            if not current_user.is_authenticated: return login.unauthorized()
            if current_user.role not in roles: abort(403)
            return fn(*a,**kw)
        return wrapped
    return deco

def parse_time_value(v):
    if v is None or isinstance(v,bool): return None
    if isinstance(v,(datetime,time)): return v.hour*60+v.minute
    if isinstance(v,(int,float)):
        if 0<=v<1:return int(round(v*1440))%1440
        return None
    s=str(v).translate(DIGITS).strip()
    if not s:return None
    m=re.search(r'(\d{1,2})\s*[:.]\s*(\d{2})',s)
    if m: h,mi,rest=int(m.group(1)),int(m.group(2)),s[m.end():]
    else:
        m=re.search(r'(?<!\d)(\d{1,2})(?!\d)(?=\s*(?:%s|%s))'%(AM,PM),s,re.I)
        if m:h,mi,rest=int(m.group(1)),0,s[m.end():]
        elif re.fullmatch(r'\d{1,2}',s):h,mi,rest=int(s),0,''
        else:return None
    if re.match(r'\s*'+PM,rest,re.I) and h<12:h+=12
    elif re.match(r'\s*'+AM,rest,re.I) and h==12:h=0
    return h*60+mi if h<=23 and mi<=59 else None

def is_blank(v): return v is None or (isinstance(v,str) and not v.strip())
def is_cont(v): return isinstance(v,str) and v.strip()=='مستمر'
def fmt_minutes(n): return f'{n//60}:{n%60:02d}'
def display(v):
    if v is None:return ''
    m=parse_time_value(v)
    if m is not None and (isinstance(v,(datetime,time)) or isinstance(v,float) and 0<=v<1):return f'{m//60:02d}:{m%60:02d}'
    return str(v)

def calculate_day_hours(days):
    ordered=sorted(days,key=lambda x:x['date']); result={x['date']:['off',0] for x in ordered}; opened=None; open_dates=[]
    def add_interval(a,b):
        cur=a
        while cur.date()<=b.date():
            d=cur.date(); ds=datetime.combine(d,time.min); de=ds+timedelta(days=1)
            mins=max(0,int((min(b,de)-max(a,ds)).total_seconds()//60))
            if d in result and mins: result[d][1]+=mins; result[d][0]='worked'
            cur=de
    for item in ordered:
        d=item['date']; a,b=item['values'][:2]; st,en=parse_time_value(a),parse_time_value(b); ac,bc=is_cont(a),is_cont(b)
        if is_blank(a) and is_blank(b): result[d]=['off',0]; continue
        if ac:
            if opened is None: result[d]=['special',0]
            elif bc: open_dates.append(d); result[d]=['continuous',0]
            elif en is not None:
                open_dates.append(d); close=datetime.combine(d,time(en//60,en%60))
                while close<=opened:close+=timedelta(days=1)
                add_interval(opened,close); opened=None; open_dates=[]
            else:result[d]=['special',0]
            continue
        if st is not None and bc:
            if opened is not None:
                for x in open_dates:
                    if result[x][0]!='worked':result[x][0]='special'
            opened=datetime.combine(d,time(st//60,st%60));open_dates=[d];result[d]=['continuous',0];continue
        if st is not None and en is not None:
            aa=datetime.combine(d,time(st//60,st%60));bb=datetime.combine(d,time(en//60,en%60))
            if bb<=aa:bb+=timedelta(days=1)
            result[d]=['worked',int((bb-aa).total_seconds()//60)];continue
        result[d]=['special',0]
    if opened is not None:
        for d in open_dates:
            if result[d][0]!='worked':result[d][0]='special'
    return {d:tuple(v) for d,v in result.items()}

def get_setting(key): return db.session.get(Setting,key)
def reference_bytes():
    s=get_setting('reference_xlsx'); return s.value if s and s.value else None

def read_reference(file_bytes):
    wb=load_workbook(io.BytesIO(file_bytes),data_only=False); ws=wb[wb.sheetnames[0]]
    starts=sorted(r.min_row for r in ws.merged_cells.ranges if r.min_col==1 and r.max_col==4 and r.min_row==r.max_row)
    employees=[]
    seen={}
    for tr in starts:
        raw_name=ws.cell(tr,1).value
        if not raw_name:continue
        base=str(raw_name).strip(); seen[base]=seen.get(base,0)+1
        name=base if seen[base]==1 else f'{base} ({seen[base]})'
        rows=[]
        for i in range(7): rows.append([ws.cell(tr+2+i,c).value for c in range(2,5)])
        employees.append((name,rows))
    wb.close()
    if not employees: raise ValueError('No employee sections found. Expected merged employee headings across A:D with seven schedule rows.')
    return employees

def get_employees(): return Employee.query.order_by(Employee.sort_order,Employee.name).all()
def ensure_days(year,month):
    last=calendar.monthrange(year,month)[1]; employees=get_employees(); ref=reference_bytes()
    schedules=dict(read_reference(ref)) if ref else {}
    for e in employees:
        schedule=schedules.get(e.name,[])
        for n in range(1,last+1):
            d=date(year,month,n)
            if not AttendanceDay.query.filter_by(employee_id=e.id,work_date=d).first():
                vals=schedule[(d.weekday()+1)%7] if schedule else ['', '', '']
                db.session.add(AttendanceDay(employee_id=e.id,work_date=d,attendance=display(vals[0]),departure=display(vals[1]),notes=display(vals[2])))
    db.session.commit()

def month_days(year,month,employee_id=None):
    q=AttendanceDay.query.filter(AttendanceDay.work_date>=date(year,month,1),AttendanceDay.work_date<=date(year,month,calendar.monthrange(year,month)[1]))
    if employee_id:q=q.filter_by(employee_id=employee_id)
    rows=q.order_by(AttendanceDay.work_date).all(); return rows

def rows_for_employee(e,year,month):
    rows=month_days(year,month,e.id); return [{'date':r.work_date,'values':[r.attendance,r.departure,r.notes],'row':r} for r in rows]

def make_month_workbooks(year,month):
    ref=reference_bytes()
    if not ref:raise ValueError('Upload the weekly reference schedule first.')
    schedules=read_reference(ref); employees=get_employees()
    if not employees:
        for i,(name,_) in enumerate(schedules):db.session.add(Employee(name=name,sort_order=i))
        db.session.commit();employees=get_employees()
    else:
        for i,(name,_) in enumerate(schedules):
            emp=Employee.query.filter_by(name=name).first()
            if not emp:db.session.add(Employee(name=name,sort_order=i))
            else:emp.sort_order=i
        db.session.commit();employees=get_employees()
    ensure_days(year,month)
    output=[];last=calendar.monthrange(year,month)[1]
    for start_day in range(1,last+1,7):
        end_day=min(start_day+6,last);period_dates=[date(year,month,n) for n in range(start_day,end_day+1)]
        wb=load_workbook(io.BytesIO(ref));ws=wb[wb.sheetnames[0]]
        title_rows=sorted(r.min_row for r in ws.merged_cells.ranges if r.min_col==1 and r.max_col==4 and r.min_row==r.max_row)
        blocks=[]
        for tr in title_rows:
            title=ws.cell(tr,1).value
            if not title:continue
            rows=list(range(tr+2,tr+9));schedule=[]
            for row in rows:
                schedule.append({'values':[ws.cell(row,c).value for c in range(2,5)],'styles':[copy(ws.cell(row,c)._style) for c in range(1,5)],'height':ws.row_dimensions[row].height})
            blocks.append({'title':str(title).strip(),'title_row':tr,'day_rows':rows,'schedule':schedule})
        for merged in list(ws.merged_cells.ranges):
            if merged.min_col==1 and merged.max_col==4:ws.unmerge_cells(str(merged))
        for block in blocks:
            for slot,actual_date in enumerate(period_dates):
                target=block['day_rows'][slot];source=block['schedule'][(actual_date.weekday()+1)%7]
                for col in range(1,5):ws.cell(target,col)._style=copy(source['styles'][col-1])
                ws.cell(target,1).value=f'{AR_WEEKDAYS[actual_date.weekday()]} {actual_date.day}/{actual_date.month}'
                for offset,value in enumerate(source['values'],2):ws.cell(target,offset).value=value
                if source['height'] is not None:ws.row_dimensions[target].height=source['height']
        if len(period_dates)<7:
            for block in reversed(blocks):ws.delete_rows(block['day_rows'][len(period_dates)],7-len(period_dates))
        new_title_rows=[];cursor=1
        for block in blocks:new_title_rows.append(cursor);cursor+=2+len(period_dates)+1
        for tr in new_title_rows:ws.merge_cells(start_row=tr,start_column=1,end_row=tr,end_column=4)
        ws.print_area=f'A1:D{max(1,cursor-1)}'
        try:ws.sheet_view.showGridLines=False
        except Exception:pass
        # Database values override the reference schedule, including intentional blanks.
        for i,(name,_) in enumerate(schedules):
            emp=Employee.query.filter_by(name=name).first()
            if not emp:continue
            tr=new_title_rows[i]
            for slot,d in enumerate(period_dates):
                rec=AttendanceDay.query.filter_by(employee_id=emp.id,work_date=d).first()
                if rec:
                    row=tr+2+slot
                    for col,val in zip((2,3,4),(rec.attendance,rec.departure,rec.notes)):
                        ws.cell(row,col).value=val or None
        bio=io.BytesIO();wb.save(bio);wb.close()
        output.append((f'{start_day:02d}-{end_day:02d} {EN_MONTHS[month-1]}.xlsx',bio.getvalue()))
    return output

def import_workbook(data,year,month):
    wb=load_workbook(io.BytesIO(data),data_only=True);ws=wb[wb.sheetnames[0]]
    starts=sorted(r.min_row for r in ws.merged_cells.ranges if r.min_col==1 and r.max_col==4 and r.min_row==r.max_row)
    imported=0;seen={}
    for tr in starts:
        raw=ws.cell(tr,1).value
        if not raw:continue
        base=str(raw).strip();seen[base]=seen.get(base,0)+1;name=base if seen[base]==1 else f'{base} ({seen[base]})'
        emp=Employee.query.filter_by(name=name).first()
        if not emp:emp=Employee(name=name,sort_order=Employee.query.count());db.session.add(emp);db.session.flush()
        for i in range(7):
            r=tr+2+i; label=str(ws.cell(r,1).value or '')
            m=re.search(r'(\d{1,2})\s*/\s*(\d{1,2})',label)
            if not m:continue
            day,mon=map(int,m.groups())
            if mon!=month or day>calendar.monthrange(year,month)[1]:continue
            d=date(year,month,day); rec=AttendanceDay.query.filter_by(employee_id=emp.id,work_date=d).first()
            if not rec:rec=AttendanceDay(employee_id=emp.id,work_date=d);db.session.add(rec)
            rec.attendance=display(ws.cell(r,2).value);rec.departure=display(ws.cell(r,3).value);rec.notes=display(ws.cell(r,4).value);rec.version=(rec.version or 0)+1;rec.updated_by=current_user.id;imported+=1
    wb.close();db.session.commit();return imported

@app.context_processor
def inject_globals(): return {'lang':request.args.get('lang') or request.cookies.get('lang','en'),'app_name':'Attendance Schedule Calendar'}
@app.route('/language/<lang>')
def language(lang):
    if lang not in ('en','ar'):abort(404)
    ref=request.referrer or ''
    target=ref if urlparse(ref).netloc==request.host else (url_for('dashboard') if current_user.is_authenticated else url_for('login'))
    resp=redirect(target);resp.set_cookie('lang',lang,max_age=31536000,samesite='Lax');return resp
@app.get('/health')
def health():
    try:db.session.execute(db.text('SELECT 1'));return {'status':'ok'},200
    except Exception:return {'status':'database unavailable'},503
@app.route('/login',methods=['GET','POST'])
def login():
    if current_user.is_authenticated:return redirect(url_for('dashboard'))
    if request.method=='POST':
        u=User.query.filter_by(email=request.form.get('email','').strip().lower(),active=True).first()
        if u and u.check_password(request.form.get('password','')):
            login_user(u,remember=bool(request.form.get('remember')))
            nxt=request.args.get('next','')
            return redirect(nxt if nxt.startswith('/') and not nxt.startswith('//') else url_for('dashboard'))
        flash('Invalid email or password.','error')
    return render_template('login.html')
@app.get('/logout')
@login_required
def logout():logout_user();return redirect(url_for('login'))
@app.get('/')
@login_required
def dashboard():
    now=date.today();year=int(request.args.get('year',now.year));month=int(request.args.get('month',now.month))
    if not 2000<=year<=2100 or not 1<=month<=12:abort(400)
    employees=get_employees();exists=bool(month_days(year,month))
    weeks=calendar.Calendar(firstweekday=6).monthdayscalendar(year,month)
    periods=[(start,min(start+6,calendar.monthrange(year,month)[1])) for start in range(1,calendar.monthrange(year,month)[1]+1,7)]
    totals=[]
    for e in employees:
        days=rows_for_employee(e,year,month);calc=calculate_day_hours([{'date':x['date'],'values':x['values']} for x in days]);mins=sum(v[1] for v in calc.values());worked=sum(v[0]=='worked' for v in calc.values());special=sum(v[0]=='special' for v in calc.values())
        totals.append({'employee':e,'minutes':mins,'worked':worked,'special':special,'days':days,'calc':calc})
    return render_template('dashboard.html',year=year,month=month,months=EN_MONTHS,employees=employees,totals=totals,has_data=exists,reference=bool(reference_bytes()),weeks=weeks,periods=periods)
@app.route('/reference',methods=['POST'])
@login_required
@role_required('admin','editor')
def upload_reference():
    f=request.files.get('reference')
    if not f or not f.filename.lower().endswith('.xlsx'):flash('Choose an .xlsx reference workbook.','error');return redirect(url_for('dashboard'))
    data=f.read()
    try: people=read_reference(data)
    except Exception as e:flash(str(e),'error');return redirect(url_for('dashboard'))
    s=get_setting('reference_xlsx') or Setting(key='reference_xlsx');s.value=data;db.session.add(s)
    for i,(name,_) in enumerate(people):
        emp=Employee.query.filter_by(name=name).first()
        if not emp:db.session.add(Employee(name=name,sort_order=i))
        else:emp.sort_order=i
    db.session.commit();audit('reference_uploaded',f.filename);db.session.commit();flash(f'Reference uploaded. {len(people)} employees detected.','success');return redirect(url_for('dashboard'))
@app.post('/generate')
@login_required
@role_required('admin','editor')
def generate():
    try:
        y=int(request.form['year']);m=int(request.form['month'])
        if y<2000 or y>2100 or m<1 or m>12:raise ValueError('Choose a valid month and year.')
        make_month_workbooks(y,m);audit('month_generated',f'{y}-{m:02d}');db.session.commit();flash('Monthly schedule periods generated from the reference workbook.','success')
    except Exception as e:db.session.rollback();flash(str(e),'error')
    return redirect(url_for('dashboard',year=request.form.get('year'),month=request.form.get('month')))
@app.get('/employee/<int:employee_id>')
@login_required
def employee_detail(employee_id):
    e=db.get_or_404(Employee,employee_id);now=date.today();y=int(request.args.get('year',now.year));m=int(request.args.get('month',now.month))
    if not 2000<=y<=2100 or not 1<=m<=12:abort(400)
    ensure_days(y,m)
    all_days=rows_for_employee(e,y,m);calc=calculate_day_hours([{'date':x['date'],'values':x['values']} for x in all_days]);week=max(0,min(5,int(request.args.get('week',0))))
    if week:
        first=1+(week-1)*7;last=min(first+6,calendar.monthrange(y,m)[1]);days=[x for x in all_days if first<=x['date'].day<=last]
    else: days=all_days
    total=sum(calc[x['date']][1] for x in days)
    return render_template('employee.html',employee=e,year=y,month=m,months=EN_MONTHS,days=days,calc=calc,total=total,week=week,week_options=range(0,6))
@app.post('/day/<int:day_id>/edit')
@login_required
@role_required('admin','editor')
def edit_day(day_id):
    r=db.get_or_404(AttendanceDay,day_id);expected=int(request.form.get('version',0))
    employee_id=r.employee_id;work_date=r.work_date;employee_name=r.employee.name
    from sqlalchemy import update
    changed=db.session.execute(update(AttendanceDay).where(AttendanceDay.id==day_id,AttendanceDay.version==expected).values(
        attendance=request.form.get('attendance','').strip(),departure=request.form.get('departure','').strip(),
        notes=request.form.get('notes','').strip(),version=expected+1,updated_at=datetime.utcnow(),updated_by=current_user.id)).rowcount
    if not changed:
        db.session.rollback();flash('This day was changed by another user. The latest values are shown; reload before editing again.','error')
    else:
        audit('day_updated',f'{employee_name} {work_date.isoformat()} v{expected+1}');db.session.commit();flash('Attendance day saved.','success')
    return redirect(url_for('employee_detail',employee_id=employee_id,year=work_date.year,month=work_date.month))
@app.get('/export/<int:year>/<int:month>')
@login_required
def export_month(year,month):
    try:files=make_month_workbooks(year,month)
    except Exception as e:flash(str(e),'error');return redirect(url_for('dashboard'))
    if len(files)==1:return send_file(io.BytesIO(files[0][1]),download_name=files[0][0],as_attachment=True)
    import zipfile
    z=io.BytesIO()
    with zipfile.ZipFile(z,'w',zipfile.ZIP_DEFLATED) as archive:
        for name,data in files:archive.writestr(name,data)
    z.seek(0);return send_file(z,download_name=f'{EN_MONTHS[month-1]}_{year}_attendance.zip',as_attachment=True,mimetype='application/zip')
@app.route('/import/<int:year>/<int:month>',methods=['POST'])
@login_required
@role_required('admin','editor')
def import_month(year,month):
    f=request.files.get('workbook')
    if not f or not f.filename.lower().endswith('.xlsx'):flash('Choose a period .xlsx workbook.','error')
    else:
        try:n=import_workbook(f.read(),year,month);audit('workbook_imported',f'{f.filename}: {n} rows');db.session.commit();flash(f'Imported {n} attendance rows.','success')
        except Exception as e:db.session.rollback();flash(f'Import failed: {e}','error')
    return redirect(url_for('dashboard',year=year,month=month))
@app.route('/admin/users')
@login_required
@role_required('admin')
def users():return render_template('users.html',users=User.query.order_by(User.created_at.desc()).all(),invites=Invite.query.filter(Invite.used_at.is_(None),Invite.expires_at>datetime.utcnow()).all())
@app.post('/admin/invite')
@login_required
@role_required('admin')
def create_invite():
    email=request.form.get('email','').strip().lower();role=request.form.get('role','editor')
    if not email or role not in ('admin','editor','viewer'):flash('Enter a valid email and role.','error');return redirect(url_for('users'))
    if User.query.filter_by(email=email).first():flash('That account already exists.','error');return redirect(url_for('users'))
    raw=secrets.token_urlsafe(32);import hashlib
    inv=Invite(email=email,role=role,token_hash=hashlib.sha256(raw.encode()).hexdigest(),expires_at=datetime.utcnow()+timedelta(days=7),created_by=current_user.id);db.session.add(inv);audit('invite_created',f'{email} ({role})');db.session.commit()
    base=os.environ.get('APP_BASE_URL',request.url_root.rstrip('/')).rstrip('/');link=f'{base}{url_for("accept_invite",token=raw)}'
    return render_template('invite_created.html',email=email,link=link)
@app.route('/invite/<token>',methods=['GET','POST'])
def accept_invite(token):
    import hashlib
    h=hashlib.sha256(token.encode()).hexdigest();inv=Invite.query.filter_by(token_hash=h,used_at=None).first_or_404()
    if inv.expires_at<datetime.utcnow():abort(410)
    if request.method=='POST':
        password=request.form.get('password','')
        if len(password)<12:flash('Password must be at least 12 characters.','error')
        else:
            u=User(email=inv.email,role=inv.role);u.set_password(password);db.session.add(u);inv.used_at=datetime.utcnow();db.session.commit();login_user(u);return redirect(url_for('dashboard'))
    return render_template('accept_invite.html',invite=inv)
@app.route('/account/password',methods=['GET','POST'])
@login_required
def change_password():
    if request.method=='POST':
        current=request.form.get('current_password','');new=request.form.get('new_password','');confirm=request.form.get('confirm_password','')
        if not current_user.check_password(current):flash('Current password is incorrect.','error')
        elif len(new)<12:flash('New password must be at least 12 characters.','error')
        elif new!=confirm:flash('New password confirmation does not match.','error')
        else:
            current_user.set_password(new);audit('password_changed');db.session.commit();flash('Password updated.','success');return redirect(url_for('dashboard'))
    return render_template('password.html')
@app.get('/admin/audit')
@login_required
@role_required('admin')
def audit_log():
    events=Audit.query.order_by(Audit.created_at.desc()).limit(250).all()
    users_by_id={u.id:u.email for u in User.query.all()}
    return render_template('audit.html',events=events,users_by_id=users_by_id)
@app.post('/admin/user/<int:user_id>/toggle')
@login_required
@role_required('admin')
def toggle_user(user_id):
    u=db.get_or_404(User,user_id)
    if u.id==current_user.id:flash('You cannot deactivate your own account.','error')
    elif u.role=='admin' and u.active and User.query.filter_by(role='admin',active=True).count()<=1:flash('At least one active administrator must remain.','error')
    else:u.active=not u.active;audit('user_status_changed',f'{u.email}: {u.active}');db.session.commit();flash('Account status updated.','success')
    return redirect(url_for('users'))
@app.errorhandler(403)
def forbidden(e):return render_template('error.html',code=403,message='You do not have permission to perform this action.'),403
@app.errorhandler(404)
def missing(e):return render_template('error.html',code=404,message='The requested page was not found.'),404

with app.app_context():
    db.create_all()
    if not User.query.filter_by(role='admin').first() and os.environ.get('ADMIN_EMAIL') and os.environ.get('ADMIN_PASSWORD'):
        if len(os.environ['ADMIN_PASSWORD'])<12:raise RuntimeError('ADMIN_PASSWORD must be at least 12 characters')
        admin=User(email=os.environ['ADMIN_EMAIL'].strip().lower(),role='admin');admin.set_password(os.environ['ADMIN_PASSWORD']);db.session.add(admin);db.session.commit()

if __name__=='__main__': app.run(host='0.0.0.0',port=int(os.environ.get('PORT',5000)),debug=False)
