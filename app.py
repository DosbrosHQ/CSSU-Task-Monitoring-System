import os, csv, io
from datetime import date, datetime
from zoneinfo import ZoneInfo
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, flash, abort, make_response
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import inspect
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from flask_wtf.csrf import CSRFProtect
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

def philippines_today():
    return datetime.now(ZoneInfo('Asia/Manila')).date()

app = Flask(__name__)
database_url = os.environ.get('DATABASE_URL', 'sqlite:///cssu_monitor_web.db')
if database_url.startswith('postgres://'):
    database_url = database_url.replace('postgres://', 'postgresql+psycopg://', 1)
elif database_url.startswith('postgresql://'):
    database_url = database_url.replace('postgresql://', 'postgresql+psycopg://', 1)
app.config.update(
    SECRET_KEY=os.environ.get('SECRET_KEY', 'dev-only-change-this-secret-before-deploying'),
    SQLALCHEMY_DATABASE_URI=database_url,
    SQLALCHEMY_TRACK_MODIFICATIONS=False,
    SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE='Lax',
    SESSION_COOKIE_SECURE=os.environ.get('RENDER', '') == 'true',
    PERMANENT_SESSION_LIFETIME=__import__('datetime').timedelta(hours=8),
)
db = SQLAlchemy(app)
csrf = CSRFProtect(app)
login_manager = LoginManager(app); login_manager.login_view = 'login'
STATUSES = ['Completed', 'Ongoing', 'Pending', 'Unresolved', 'Cancelled']
PRIORITIES = ['Low', 'Normal', 'High', 'Urgent']

class User(UserMixin, db.Model):
    id=db.Column(db.Integer, primary_key=True); username=db.Column(db.String(80), unique=True, nullable=False)
    full_name=db.Column(db.String(160), nullable=False); role=db.Column(db.String(10), nullable=False)
    password_hash=db.Column(db.String(255), nullable=False); active=db.Column(db.Boolean, default=True, nullable=False)
    created_at=db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
class Category(db.Model):
    id=db.Column(db.Integer, primary_key=True); name=db.Column(db.String(160), unique=True, nullable=False); active=db.Column(db.Boolean, default=True)
class TaskOption(db.Model):
    id=db.Column(db.Integer, primary_key=True); category_id=db.Column(db.Integer, db.ForeignKey('category.id'), nullable=False)
    task_name=db.Column(db.String(200), nullable=False); active=db.Column(db.Boolean, default=True)
    indicator_type=db.Column(db.String(12), nullable=False, default='regular'); notes=db.Column(db.Text, default='')
    category=db.relationship('Category')
class TaskLog(db.Model):
    id=db.Column(db.Integer, primary_key=True); staff_id=db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    task_date=db.Column(db.Date, nullable=False); category_id=db.Column(db.Integer, db.ForeignKey('category.id'))
    task_option_id=db.Column(db.Integer, db.ForeignKey('task_option.id')); task_title=db.Column(db.String(240), nullable=False)
    quantity=db.Column(db.Float, default=0); status=db.Column(db.String(30), nullable=False); priority=db.Column(db.String(20), nullable=False)
    start_time=db.Column(db.String(20)); end_time=db.Column(db.String(20)); details=db.Column(db.Text); issue=db.Column(db.Text)
    endorsement=db.Column(db.Text); endorsed_to=db.Column(db.String(160)); created_at=db.Column(db.DateTime, default=datetime.utcnow)
    updated_at=db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    staff=db.relationship('User'); category=db.relationship('Category')
class DelegatedTask(db.Model):
    id=db.Column(db.Integer, primary_key=True); title=db.Column(db.String(240), nullable=False)
    category_id=db.Column(db.Integer, db.ForeignKey('category.id')); task_option_id=db.Column(db.Integer, db.ForeignKey('task_option.id'))
    assigned_to=db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    assigned_by=db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False); assigned_date=db.Column(db.Date, default=date.today)
    due_date=db.Column(db.Date); priority=db.Column(db.String(20), default='Normal'); instructions=db.Column(db.Text)
    status=db.Column(db.String(30), default='Assigned'); completion_note=db.Column(db.Text)
    started_at=db.Column(db.DateTime); completed_at=db.Column(db.DateTime); created_at=db.Column(db.DateTime, default=datetime.utcnow)
    updated_at=db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    staff=db.relationship('User', foreign_keys=[assigned_to]); assigner=db.relationship('User', foreign_keys=[assigned_by]); category=db.relationship('Category'); indicator=db.relationship('TaskOption')
class AuditLog(db.Model):
    id=db.Column(db.Integer, primary_key=True); user_id=db.Column(db.Integer, db.ForeignKey('user.id'))
    action=db.Column(db.String(240), nullable=False); record_type=db.Column(db.String(60)); record_id=db.Column(db.Integer)
    timestamp=db.Column(db.DateTime, default=datetime.utcnow); user=db.relationship('User')

@login_manager.user_loader
def load_user(uid): return db.session.get(User, int(uid))
def admin_required(fn):
    @wraps(fn)
    @login_required
    def wrapped(*a, **kw):
        if current_user.role != 'admin': abort(403)
        return fn(*a, **kw)
    return wrapped
def audit(action, kind=None, rid=None):
    db.session.add(AuditLog(user_id=current_user.id, action=action, record_type=kind, record_id=rid)); db.session.commit()
def seed():
    db.create_all()
    # Add missing columns without dropping or resetting existing records.
    # Use the actual SQLAlchemy table names (TaskOption -> task_option,
    # DelegatedTask -> delegated_task). create_all() creates missing tables first.
    with db.engine.begin() as conn:
        option_table = TaskOption.__tablename__
        option_cols = {c["name"] for c in inspect(db.engine).get_columns(option_table)}
        if "indicator_type" not in option_cols:
            conn.exec_driver_sql(f"ALTER TABLE {option_table} ADD COLUMN indicator_type VARCHAR(12) NOT NULL DEFAULT 'regular'")
        if "notes" not in option_cols:
            conn.exec_driver_sql(f"ALTER TABLE {option_table} ADD COLUMN notes TEXT")
        delegation_table = DelegatedTask.__tablename__
        delegation_cols = {c["name"] for c in inspect(db.engine).get_columns(delegation_table)}
        if "task_option_id" not in delegation_cols:
            conn.exec_driver_sql(f"ALTER TABLE {delegation_table} ADD COLUMN task_option_id INTEGER")
    if not User.query.first():
        pw=os.environ.get('ADMIN_PASSWORD')
        if not pw:
            pw='ChangeMe123!'
            app.logger.warning('Using starter admin password. Set ADMIN_PASSWORD in Render and change it immediately.')
        db.session.add(User(username='admin',full_name='CSSU Administrator',role='admin',password_hash=generate_password_hash(pw)))
    # Correct the existing misspelled indicator in place to avoid creating a duplicate.
    old_form_indicator = TaskOption.query.filter_by(task_name='Monitor Reproduction of Froms').first()
    if old_form_indicator:
        old_form_indicator.task_name = 'Monitor Reproduction of Forms'
        TaskLog.query.filter_by(task_option_id=old_form_indicator.id).update(
            {TaskLog.task_title: 'Monitor Reproduction of Forms'}, synchronize_session=False)
    defaults=[
      ('Strategic Functions',[
        ('Attended Information Dissemination','admin','Attended the dissemination of information in the conducted monthly meeting of non-clinical nursing units per semester'),
        ('Attended Strategic Monitoring','regular','Attended the scheduled monthly strategic monitoring for non-clinical nursing units and cascaded relevant information during the area monthly meetings within the prescribed timeline.')
      ]),
      ('Core Functions',[
        ('Attended Information Dissemination','regular','Attended the dissemination of information in the conducted monthly meeting of Nurse supervisor per semester'),
        ('Attend LDI','regular','Attending in at least one (1) Leadership Development Initiative (LDI) per semester, with complete documentation properly filed.'),
        ('Create and Submit Monthly Inventory','regular','Creation and submission of duly signed monthly inventory reports within the set deadlines, with no identified errors.'),
        ('Preparation and Release of Supplies','regular','Ensure 100% accuracy in the preparation and release of all available medical supplies requested via Medix System and RIS forms, with no recorded discrepancies'),
        ('Reproduction of Forms','regular','Ensure the reproduction of hospital-coded forms within the given timeline.'),
        ('Consolidation of NBB attachments','regular','Ensure timely and accurate (100%) consolidation of NBB attachments, with no identified discrepancies, within the given timeframe'),
        ('Request through Wish System','regular','Maintain 100% accuracy in the requisition and collection of medical supplies requested through the WISH system, with zero recorded discrepancies.'),
        ('Participation in NPIS Phase 2','regular','Participation in the implementation of NPIS Phase 2 in the unit within the given timeline'),
        ('Sterilization for Medical Instruments','regular','Sterilization procedures for all medical instruments were completed within the defined timeframe in accordance with established standards.'),
        ('Monitor Reported Incidents','admin','100% monitoring and documentation of all identified reportable incidents were completed within the specified timeframe.'),
        ('Incidents Reported','admin','All identified reportable incidents are documented within the prescribed timeframe'),
        ('Attend Nurse Supervisors Meeting','admin','Attended all the monthly meetings of the Nurse Supervisors conducted by the Nursing Service Division within the semester.'),
        ('PPMP Consolidation','admin','Consolidation and submission of duly signed Indicative PPMP of the Nursing Service Division for 2027 within the prescribed timeline'),
        ('Standard Registry for Medical Supplies','admin','Creation and submission of approved standardized registry for medical supplies within the prescribed timeline.'),
        ('Submit Documents for RFAs','admin','Ensuring the timely compliance and submission of all required documents for RFAs within the given timeline'),
        ('Monitor Compliance of staff in NPIS Phase 2','admin','Monitoring of staff compliance in the implementation of NPIS Phase 2 in the unit within the prescribed period'),
        ('Monitor Inventory Reports','admin','Monitoring of submitted duly signed inventory reports within the given timeline.'),
        ('Monitor Signed Monthly Schedule','admin','Monitoring of submitted of duly signed monthly schedules for the non-clinical nursing units within the semester.'),
        ('Monitor Reproduction of Forms','admin','Monitoring the accuracy and complete reproduction of controlled hospital forms throughout the semester'),
        ('Monitor Entries on WISH Systems','admin','Monitoring the completeness and quality of medical supplies collected through the WISH system'),
        ('Monitor Supplies on Medix and RIS','admin','Monitoring the completeness of requested medical supplies through Medix System and RIS form and released with no recorded discrepancies'),
        ('Monitor Staff Involvement in LDI','admin','Participation in and monitoring staff involvement in at least one (1) Leadership Development Initiative (LDI) per semester with complete documentation on file'),
        ('Submit Monthly Schedule','admin','Prepared and submitted duly signed monthly schedules for the units within the prescribed timeline.'),
        ('Submit Signed NBB','admin','Submission of duly signed documents and monitoring of at least one (1) NBB fund replenishment within the semester.')
      ]),
      ('Support Functions',[
        ('Monitor Submitted Documents','admin','Monitoring of staff adherence to the submission of all mandatory statutory and regulatory documents with no corrections required within the given period.'),
        ('Submitted Precise Documents','regular','Submission of mandatory statutory and regulatory documents was completed within the semester with no corrections needed.')
      ])
    ]
    for old_name in ['Receiving and Decontamination','Preparation and Packaging','Sterilization','Storage and Distribution','Quality and Safety','Other CSSU Activities']:
        old=Category.query.filter_by(name=old_name).first()
        if old: old.active=False
    for category_name,indicators in defaults:
        category=Category.query.filter_by(name=category_name).first()
        if not category:
            category=Category(name=category_name); db.session.add(category); db.session.flush()
        category.active=True
        for indicator_name,indicator_type,indicator_notes in indicators:
            option=TaskOption.query.filter_by(category_id=category.id,task_name=indicator_name).first()
            if not option:
                option=TaskOption(category_id=category.id,task_name=indicator_name); db.session.add(option)
            option.active=True
            option.indicator_type=indicator_type
            if not option.notes: option.notes=indicator_notes
    db.session.commit()

@app.context_processor
def globals_for_templates(): return {'STATUSES':STATUSES,'PRIORITIES':PRIORITIES,'today':philippines_today()}
@app.route('/')
def index(): return redirect(url_for('dashboard') if current_user.is_authenticated else url_for('login'))
@app.route('/login', methods=['GET','POST'])
def login():
    if request.method=='POST':
        u=User.query.filter_by(username=request.form.get('username','').strip(), active=True).first()
        if u and check_password_hash(u.password_hash, request.form.get('password','')):
            login_user(u); audit('Signed in'); return redirect(url_for('dashboard'))
        flash('Invalid username or password.','danger')
    return render_template('login.html')
@app.post('/logout')
@login_required
def logout(): audit('Signed out'); logout_user(); return redirect(url_for('login'))
@app.route('/change-password', methods=['GET','POST'])
@login_required
def change_password():
    if request.method=='POST':
        old=request.form.get('current_password',''); new=request.form.get('new_password','')
        if not check_password_hash(current_user.password_hash,old): flash('Current password is incorrect.','danger')
        elif len(new)<12: flash('Use a password with at least 12 characters.','danger')
        elif new != request.form.get('confirm_password'): flash('New passwords do not match.','danger')
        else:
            current_user.password_hash=generate_password_hash(new); db.session.commit(); audit('Changed password'); flash('Password updated.','success'); return redirect(url_for('dashboard'))
    return render_template('password.html')
@app.post('/admin/reset-monitoring-data')
@admin_required
def reset_monitoring_data():
    # Permanently clear submitted indicator entries and delegated assignments.
    entry_count = db.session.query(TaskLog).delete(synchronize_session=False)
    delegation_count = db.session.query(DelegatedTask).delete(synchronize_session=False)
    db.session.add(AuditLog(
        user_id=current_user.id,
        action=f'Reset monitoring data: deleted {entry_count} indicator entries and {delegation_count} delegated assignments',
        record_type='monitoring_data_reset',
        record_id=None
    ))
    db.session.commit()
    flash(f'Reset completed. Deleted {entry_count} indicator entries and {delegation_count} delegated assignments. Staff, categories, indicators, and audit history were retained.', 'success')
    return redirect(url_for('dashboard'))

@app.route('/dashboard')
@login_required
def dashboard():
    month=request.args.get('month',philippines_today().strftime('%Y-%m'))
    try: start=date.fromisoformat(month+'-01'); end=date(start.year+start.month//12, start.month%12+1,1)
    except ValueError: month=philippines_today().strftime('%Y-%m'); start=philippines_today().replace(day=1); end=date(start.year+start.month//12,start.month%12+1,1)
    q=TaskLog.query.filter(TaskLog.task_date>=start,TaskLog.task_date<end)
    if current_user.role!='admin': q=q.filter_by(staff_id=current_user.id)
    logs=q.all(); assignments=DelegatedTask.query.filter(DelegatedTask.status.in_(['Assigned','In Progress']))
    if current_user.role!='admin': assignments=assignments.filter_by(assigned_to=current_user.id)
    counts={s:sum(x.status==s for x in logs) for s in STATUSES}
    all_time_status_counts={s:0 for s in STATUSES}
    all_time_logs=[]
    if current_user.role == 'admin':
        all_time_logs=TaskLog.query.all()
        for entry in all_time_logs:
            if entry.status in all_time_status_counts:
                all_time_status_counts[entry.status] += 1
    staff_counts={u.full_name:0 for u in User.query.filter_by(role='staff',active=True).order_by(User.full_name).all()} if current_user.role=='admin' else {}
    for x in logs: staff_counts[x.staff.full_name]=staff_counts.get(x.staff.full_name,0)+1
    staff_counts=dict(sorted(staff_counts.items(), key=lambda item: item[1], reverse=True))
    # Staff engagement chart is cumulative across all dates, not limited by the dashboard month filter.
    staff_engagement_counts = {}
    if current_user.role == 'admin':
        active_staff = User.query.filter_by(role='staff', active=True).order_by(User.full_name).all()
        staff_engagement_counts = {u.full_name: TaskLog.query.filter_by(staff_id=u.id).count() for u in active_staff}
        staff_engagement_counts = dict(sorted(staff_engagement_counts.items(), key=lambda item: item[1], reverse=True))
    category_progress = {
        'Strategic Functions': {'Completed': 0, 'Partial': 0, 'Delegated': 0},
        'Core Functions': {'Completed': 0, 'Partial': 0, 'Delegated': 0},
        'Support Functions': {'Completed': 0, 'Partial': 0, 'Delegated': 0}
    }
    if current_user.role == 'admin':
        all_time_logs = TaskLog.query.all()
        all_delegations = DelegatedTask.query.all()
        option_category_ids = {o.id: o.category_id for o in TaskOption.query.all()}
        category_names = {c.id: c.name for c in Category.query.all()}
        # A delegated indicator is counted as Delegated even if an output record also exists.
        delegated_pairs = set()
        for delegation in all_delegations:
            category_id = delegation.category_id or option_category_ids.get(delegation.task_option_id)
            category_name = category_names.get(category_id)
            if category_name in category_progress:
                category_progress[category_name]['Delegated'] += 1
            if delegation.task_option_id:
                delegated_pairs.add((delegation.assigned_to, delegation.task_option_id))
        for entry in all_time_logs:
            category_id = entry.category_id or option_category_ids.get(entry.task_option_id)
            category_name = category_names.get(category_id)
            if category_name not in category_progress:
                continue
            if entry.task_option_id and (entry.staff_id, entry.task_option_id) in delegated_pairs:
                continue
            progress_status = 'Completed' if entry.status == 'Completed' else 'Partial'
            category_progress[category_name][progress_status] += 1
    progress_totals = {
        status: sum(category_progress[category][status] for category in category_progress)
        for status in ['Completed', 'Partial', 'Delegated']
    }
    staff_notifications = []
    if current_user.role == 'admin':
        staff_notifications = (AuditLog.query.join(User, AuditLog.user_id == User.id)
            .filter(User.role == 'staff')
            .filter(~AuditLog.action.in_(['Signed in', 'Signed out']))
            .order_by(AuditLog.timestamp.desc(), AuditLog.id.desc())
            .limit(30).all())
    return render_template('dashboard.html',month=month,logs=logs,counts=counts,staff_counts=staff_counts,
        open_count=assignments.count(),staff_engagement_counts=staff_engagement_counts,
        category_progress=category_progress,progress_totals=progress_totals,
        staff_notifications=staff_notifications)
@app.route('/admin/dashboard/export.xlsx')
@admin_required
def export_dashboard_excel():
    workbook = Workbook()
    overview = workbook.active
    overview.title = 'Dashboard Summary'
    categories = ['Strategic Functions', 'Core Functions', 'Support Functions']
    statuses = ['Completed', 'Partial', 'Delegated']
    all_logs = TaskLog.query.order_by(TaskLog.task_date.asc(), TaskLog.id.asc()).all()
    all_delegations = DelegatedTask.query.order_by(DelegatedTask.created_at.asc(), DelegatedTask.id.asc()).all()
    options = {item.id: item for item in TaskOption.query.all()}
    category_map = {item.id: item.name for item in Category.query.all()}
    category_progress = {name: {status: 0 for status in statuses} for name in categories}
    delegated_pairs = set()
    for assignment in all_delegations:
        category_id = assignment.category_id or (options.get(assignment.task_option_id).category_id if options.get(assignment.task_option_id) else None)
        category_name = category_map.get(category_id)
        if category_name in category_progress:
            category_progress[category_name]['Delegated'] += 1
        if assignment.task_option_id:
            delegated_pairs.add((assignment.assigned_to, assignment.task_option_id))
    for entry in all_logs:
        category_id = entry.category_id or (options.get(entry.task_option_id).category_id if options.get(entry.task_option_id) else None)
        category_name = category_map.get(category_id)
        if category_name not in category_progress:
            continue
        if entry.task_option_id and (entry.staff_id, entry.task_option_id) in delegated_pairs:
            continue
        category_progress[category_name]['Completed' if entry.status == 'Completed' else 'Partial'] += 1
    totals = {status: sum(category_progress[name][status] for name in categories) for status in statuses}
    overview.append(['CSSU Indicators Monitoring — Admin Dashboard'])
    overview.append(['Generated (Philippine time)', datetime.now(ZoneInfo('Asia/Manila')).strftime('%Y-%m-%d %H:%M:%S')])
    overview.append(['Coverage', 'All historical indicator entries and delegations'])
    overview.append([])
    overview.append(['Progress Status', 'Total'])
    for status in statuses:
        overview.append([status, totals[status]])
    staff_sheet = workbook.create_sheet('Staff Engagement')
    staff_sheet.append(['Staff Member', 'Indicator Entries Encoded'])
    active_staff = User.query.filter_by(role='staff', active=True).order_by(User.full_name).all()
    for person in active_staff:
        staff_sheet.append([person.full_name, sum(1 for entry in all_logs if entry.staff_id == person.id)])
    category_sheet = workbook.create_sheet('Category Progress')
    category_sheet.append(['Major Final Output', 'Completed', 'Partial', 'Delegated', 'Total'])
    for name in categories:
        values = category_progress[name]
        category_sheet.append([name, values['Completed'], values['Partial'], values['Delegated'], sum(values.values())])
    entries_sheet = workbook.create_sheet('Indicator Entries')
    entries_sheet.append(['Entry ID', 'Entry Date', 'Staff Member', 'Category', 'Indicator', 'Quantity', 'Status', 'Priority', 'Details / Notes', 'Issue / Reason', 'Endorsement', 'Endorsed To'])
    for entry in all_logs:
        entries_sheet.append([entry.id, entry.task_date.isoformat() if entry.task_date else '', entry.staff.full_name if entry.staff else '', entry.category.name if entry.category else category_map.get(options.get(entry.task_option_id).category_id, '') if options.get(entry.task_option_id) else '', entry.task_title or '', entry.quantity, entry.status, entry.priority, entry.details or '', entry.issue or '', entry.endorsement or '', entry.endorsed_to or ''])
    delegated_sheet = workbook.create_sheet('Delegated Indicators')
    delegated_sheet.append(['Delegation ID', 'Indicator', 'Category', 'Assigned To', 'Assigned By', 'Assigned Date', 'Due Date', 'Priority', 'Status', 'Instructions', 'Completion Note'])
    for item in all_delegations:
        delegated_sheet.append([item.id, item.title, item.category.name if item.category else category_map.get(options.get(item.task_option_id).category_id, '') if options.get(item.task_option_id) else '', item.staff.full_name if item.staff else '', item.assigner.full_name if item.assigner else '', item.assigned_date.isoformat() if item.assigned_date else '', item.due_date.isoformat() if item.due_date else '', item.priority or '', item.status or '', item.instructions or '', item.completion_note or ''])
    header_fill = PatternFill('solid', fgColor='17365D')
    for sheet in workbook.worksheets:
        sheet.freeze_panes = 'A2'
        if sheet.max_row >= 1 and sheet.max_column >= 1:
            for cell in sheet[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            sheet.auto_filter.ref = sheet.dimensions
        for column_cells in sheet.columns:
            width = min(max(max(len(str(cell.value or '')) for cell in column_cells) + 2, 12), 48)
            sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = width
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical='top', wrap_text=True)
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    response = make_response(output.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = 'attachment; filename=CSSU_Dashboard_Export.xlsx'
    return response

@app.route('/tasks', methods=['GET','POST'])
@login_required
def tasks():
    if request.method=='POST':
        try:
            d=date.fromisoformat(request.form['task_date'])
            qty=float(request.form.get('quantity') or 0)
            indicator_id=int(request.form.get('indicator_id') or 0)
        except (ValueError,KeyError):
            flash('Enter a valid date, quantity and indicator.','danger')
            return redirect(url_for('tasks'))
        option=db.session.get(TaskOption,indicator_id)
        if not option or not option.active or not option.category or not option.category.active or (option.indicator_type=='admin' and current_user.role!='admin') or qty<0:
            abort(400)
        if current_user.role != 'admin':
            assigned = DelegatedTask.query.filter_by(
                assigned_to=current_user.id, task_option_id=option.id
            ).first()
            if not assigned:
                abort(403)
        status=request.form.get('status','')
        if status not in STATUSES: abort(400)
        note=request.form.get('details','').strip() or (option.notes or '')
        log=TaskLog(staff_id=current_user.id,task_date=d,category_id=option.category_id,task_option_id=option.id,
          task_title=option.task_name,quantity=qty,status=status,priority=request.form.get('priority','Normal'),
          start_time=request.form.get('start_time'),end_time=request.form.get('end_time'),details=note,
          issue=request.form.get('issue'),endorsement=request.form.get('endorsement'),endorsed_to=request.form.get('endorsed_to'))
        db.session.add(log); db.session.commit(); audit('Created indicator record','indicator',log.id)
        flash('Indicator record saved.','success')
        return redirect(url_for('tasks'))
    q=TaskLog.query.order_by(TaskLog.task_date.desc(),TaskLog.id.desc())
    option_q=TaskOption.query.join(Category).filter(TaskOption.active.is_(True),Category.active.is_(True))
    if current_user.role!='admin':
        # Staff may view and enter only indicators specifically delegated to them.
        assigned_option_ids = db.session.query(DelegatedTask.task_option_id).filter(
            DelegatedTask.assigned_to == current_user.id,
            DelegatedTask.task_option_id.isnot(None)
        )
        q=q.filter(
            TaskLog.staff_id == current_user.id,
            TaskLog.task_option_id.in_(assigned_option_ids)
        )
        option_q=option_q.filter(TaskOption.id.in_(assigned_option_ids))
    options=option_q.order_by(Category.name,TaskOption.task_name).all()
    return render_template('tasks.html',logs=q.limit(250).all(),
        categories=Category.query.filter_by(active=True).order_by(Category.name).all(),options=options,today=philippines_today())

@app.post('/tasks/<int:tid>/update')
@login_required
def update_task(tid):
    x=db.session.get(TaskLog,tid) or abort(404)
    if current_user.role!='admin' and x.staff_id!=current_user.id: abort(403)
    if current_user.role == 'admin':
        try:
            edited_date = date.fromisoformat(request.form.get('task_date', str(x.task_date)))
        except (ValueError, TypeError):
            flash('Enter a valid indicator entry date.', 'danger')
            return redirect(url_for('tasks'))
        x.task_date=edited_date
        x.status=request.form.get('status',x.status)
        x.priority=request.form.get('priority',x.priority)
        x.endorsement=request.form.get('endorsement',x.endorsement)
        x.endorsed_to=request.form.get('endorsed_to',x.endorsed_to)
        x.issue=request.form.get('issue',x.issue)
        x.details=request.form.get('details',x.details)
        start_time=request.form.get('start_time',x.start_time) or None
        end_time=request.form.get('end_time',x.end_time) or None
        for label, value in [('Start time', start_time), ('End time', end_time)]:
            if value and not __import__('re').fullmatch(r'(?:[01]\\d|2[0-3]):[0-5]\\d', value):
                flash(label+' must be in HH:MM format.', 'danger')
                return redirect(url_for('tasks'))
        x.start_time=start_time
        x.end_time=end_time
        audit_action='Administrator updated indicator record'
    else:
        # Staff may edit their own indicator entry date and details only.
        try:
            edited_date = date.fromisoformat(request.form.get('task_date', str(x.task_date)))
        except (ValueError, TypeError):
            flash('Enter a valid indicator entry date.', 'danger')
            return redirect(url_for('tasks'))
        x.task_date=edited_date
        x.details=request.form.get('details',x.details)
        start_time=request.form.get('start_time',x.start_time) or None
        end_time=request.form.get('end_time',x.end_time) or None
        for label, value in [('Start time', start_time), ('End time', end_time)]:
            if value and not __import__('re').fullmatch(r'(?:[01]\\d|2[0-3]):[0-5]\\d', value):
                flash(label+' must be in HH:MM format.', 'danger')
                return redirect(url_for('tasks'))
        x.start_time=start_time
        x.end_time=end_time
        audit_action='Staff updated indicator entry date, time and details'
    db.session.commit()
    audit(audit_action,'indicator',x.id)
    flash('Indicator record details updated.' if current_user.role!='admin' else 'Indicator record updated.','success')
    return redirect(url_for('tasks'))
@app.post('/tasks/<int:tid>/delete')
@login_required
def delete_task(tid):
    x=db.session.get(TaskLog,tid) or abort(404)
    if current_user.role!='admin' and x.staff_id!=current_user.id:
        abort(403)
    label=x.task_title
    owner=x.staff.full_name if x.staff else 'Unknown staff'
    record_id=x.id
    db.session.delete(x)
    db.session.commit()
    audit(('Administrator' if current_user.role=='admin' else 'Staff')+' deleted indicator record: '+label+' (staff: '+owner+')','indicator',record_id)
    flash('Indicator entry deleted.','success')
    return redirect(url_for('tasks'))

@app.route('/assignments')
@login_required
def assignments():
    q=DelegatedTask.query.order_by(DelegatedTask.due_date.asc().nullslast(),DelegatedTask.id.desc())
    if current_user.role!='admin': q=q.filter_by(assigned_to=current_user.id)
    options=TaskOption.query.join(Category).filter(TaskOption.active.is_(True),Category.active.is_(True)).order_by(Category.name,TaskOption.task_name).all()
    return render_template('assignments.html',items=q.limit(300).all(),
        staff=User.query.filter_by(role='staff',active=True).order_by(User.full_name).all(),
        categories=Category.query.filter_by(active=True).order_by(Category.name).all(),options=options,today=philippines_today())
@app.post('/assignments/create')
@admin_required
def create_assignment():
    try:
        assignee=request.form['assigned_to']
        indicator_id=int(request.form['indicator_id'])
        due=date.fromisoformat(request.form['due_date']) if request.form.get('due_date') else None
    except (ValueError,KeyError):
        flash('Select a valid staff member, indicator and due date.','danger')
        return redirect(url_for('assignments'))
    option=db.session.get(TaskOption,indicator_id)
    if not option or not option.active or not option.category or not option.category.active:
        flash('Choose an active indicator.','danger')
        return redirect(url_for('assignments'))
    if assignee=='all':
        members=User.query.filter_by(role='staff',active=True).order_by(User.full_name).all()
        if not members:
            flash('There are no active staff accounts to receive this indicator.','warning')
            return redirect(url_for('assignments'))
    else:
        try: member=db.session.get(User,int(assignee))
        except ValueError: member=None
        if not member or member.role!='staff' or not member.active:
            flash('Choose an active staff account or All Active Staff.','danger')
            return redirect(url_for('assignments'))
        members=[member]
    instructions=request.form.get('instructions','').strip() or (option.notes or '')
    created=[]
    for member in members:
        item=DelegatedTask(title=option.task_name,category_id=option.category_id,task_option_id=option.id,
            assigned_to=member.id,assigned_by=current_user.id,due_date=due,priority=request.form.get('priority','Normal'),
            instructions=instructions)
        db.session.add(item)
        db.session.flush()
        created.append(item.id)
    db.session.commit()
    for item_id in created: audit('Delegated indicator','delegated_indicator',item_id)
    recipient_label = 'all active staff ('+str(len(created))+')' if assignee=='all' else members[0].full_name
    if due and due < philippines_today():
        flash('OVERDUE ASSIGNMENT ALERT: The due date '+due.isoformat()+' is in the past. This indicator was delegated to '+recipient_label+'. Please review the overdue assignment.','danger')
    else:
        flash('Indicator delegated to '+recipient_label+'.','success')
    return redirect(url_for('assignments'))
@app.post('/assignments/<int:tid>/update')
@login_required
def update_assignment(tid):
    x=db.session.get(DelegatedTask,tid) or abort(404)
    if current_user.role!='admin' and x.assigned_to!=current_user.id: abort(403)
    status=request.form.get('status',x.status); note=request.form.get('completion_note','').strip()
    if status not in ['Assigned','In Progress','Completed','Unable to Complete']: abort(400)
    if status in ['Completed','Unable to Complete'] and not note: flash('A note is required for completed or unable-to-complete tasks.','danger'); return redirect(url_for('assignments'))
    x.status=status; x.completion_note=note
    if status=='In Progress' and not x.started_at: x.started_at=datetime.utcnow()
    if status in ['Completed','Unable to Complete']: x.completed_at=datetime.utcnow()
    db.session.commit(); audit('Updated delegated task','delegated_task',x.id); flash('Assignment updated.','success'); return redirect(url_for('assignments'))
@app.route('/admin/staff',methods=['GET','POST'])
@admin_required
def staff_admin():
    if request.method=='POST':
        username=request.form.get('username','').strip(); name=request.form.get('full_name','').strip()
        if not username or not name or User.query.filter_by(username=username).first(): flash('Enter a unique username and full name.','danger')
        else:
            u=User(username=username,full_name=name,role='staff',password_hash=generate_password_hash('TempPass123!')); db.session.add(u); db.session.commit(); audit('Created staff account','user',u.id); flash('Staff account created. Temporary password: TempPass123! Ask the user to change it immediately.','success')
        return redirect(url_for('staff_admin'))
    return render_template('staff.html',users=User.query.order_by(User.full_name).all())
@app.post('/admin/staff/<int:uid>/toggle')
@admin_required
def toggle_staff(uid):
    u=db.session.get(User,uid) or abort(404)
    if u.id==current_user.id: flash('You cannot deactivate your own account.','danger')
    else: u.active=not u.active; db.session.commit(); audit('Changed staff account active state','user',u.id); flash('Account status updated.','success')
    return redirect(url_for('staff_admin'))
@app.post('/admin/staff/<int:uid>/delete')
@admin_required
def delete_staff(uid):
    u=db.session.get(User,uid) or abort(404)
    if u.id==current_user.id:
        flash('You cannot delete your own account.','danger')
        return redirect(url_for('staff_admin'))

    # Permanently remove this user's activity and delegation history first
    # to satisfy foreign-key constraints, then remove their audit entries.
    # Delegations are removed whether the user received or issued them.
    username=u.username
    full_name=u.full_name
    db.session.query(TaskLog).filter(TaskLog.staff_id==uid).delete(synchronize_session=False)
    db.session.query(DelegatedTask).filter(
        (DelegatedTask.assigned_to==uid) | (DelegatedTask.assigned_by==uid)
    ).delete(synchronize_session=False)
    db.session.query(AuditLog).filter(AuditLog.user_id==uid).delete(synchronize_session=False)
    db.session.delete(u)
    db.session.commit()

    # Keep an audit entry for the administrator who performed the deletion.
    audit('Permanently deleted staff account and associated records: '+full_name+' ('+username+')','user',uid)
    flash('Staff account and its indicator records, delegations and audit history were permanently deleted.','success')
    return redirect(url_for('staff_admin'))

@app.route('/admin/categories',methods=['GET','POST'])
@admin_required
def categories_admin():
    if request.method=='POST':
        name=request.form.get('name','').strip()
        if name and not Category.query.filter_by(name=name).first():
            db.session.add(Category(name=name)); db.session.commit(); audit('Created category','category')
            flash('Category added.','success')
        else: flash('Enter a unique category name.','danger')
        return redirect(url_for('categories_admin'))
    return render_template('categories.html',categories=Category.query.order_by(Category.name).all(),
        options=TaskOption.query.order_by(TaskOption.task_name).all())
@app.post('/admin/categories/<int:cid>/toggle')
@admin_required
def toggle_category(cid):
    c=db.session.get(Category,cid) or abort(404); c.active=not c.active
    db.session.commit(); audit('Changed category active state','category',cid)
    return redirect(url_for('categories_admin'))
@app.post('/admin/categories/<int:cid>/delete')
@admin_required
def delete_category(cid):
    c=db.session.get(Category,cid) or abort(404)
    used=(TaskLog.query.filter_by(category_id=cid).first() or DelegatedTask.query.filter_by(category_id=cid).first() or
          TaskLog.query.join(TaskOption,TaskLog.task_option_id==TaskOption.id).filter(TaskOption.category_id==cid).first() or
          DelegatedTask.query.join(TaskOption,DelegatedTask.task_option_id==TaskOption.id).filter(TaskOption.category_id==cid).first())
    if used:
        c.active=False; TaskOption.query.filter_by(category_id=cid).update({TaskOption.active:False})
        action='Deactivated category with history'
        flash('Category has historical records; it and its indicators were deactivated.','warning')
    else:
        TaskOption.query.filter_by(category_id=cid).delete(synchronize_session=False); db.session.delete(c)
        action='Deleted category'; flash('Category and its indicators deleted.','success')
    db.session.commit(); audit(action,'category',cid)
    return redirect(url_for('categories_admin'))
@app.post('/admin/options')
@admin_required
def add_option():
    name=request.form.get('task_name','').strip(); cid=request.form.get('category_id')
    kind=request.form.get('indicator_type','regular'); notes=request.form.get('notes','').strip()
    if name and cid and kind in ['regular','admin']:
        db.session.add(TaskOption(category_id=int(cid),task_name=name,indicator_type=kind,notes=notes))
        db.session.commit(); audit('Created indicator','indicator'); flash('Indicator added.','success')
    else: flash('Enter an indicator name, category and designation.','danger')
    return redirect(url_for('categories_admin'))
@app.post('/admin/options/<int:oid>/update')
@admin_required
def update_option(oid):
    o=db.session.get(TaskOption,oid) or abort(404)
    name=request.form.get('task_name','').strip(); kind=request.form.get('indicator_type','regular')
    if not name or kind not in ['regular','admin']:
        flash('Enter a valid indicator name and designation.','danger')
    else:
        o.task_name=name; o.indicator_type=kind; o.notes=request.form.get('notes','').strip()
        db.session.commit(); audit('Updated indicator','indicator',oid); flash('Indicator updated.','success')
    return redirect(url_for('categories_admin'))
@app.post('/admin/options/<int:oid>/toggle')
@admin_required
def toggle_option(oid):
    o=db.session.get(TaskOption,oid) or abort(404); o.active=not o.active
    db.session.commit(); audit('Changed indicator active state','indicator',oid)
    return redirect(url_for('categories_admin'))
@app.post('/admin/options/<int:oid>/delete')
@admin_required
def delete_option(oid):
    o=db.session.get(TaskOption,oid) or abort(404)
    used=TaskLog.query.filter_by(task_option_id=oid).first() or DelegatedTask.query.filter_by(task_option_id=oid).first()
    if used:
        o.active=False; action='Deactivated indicator with history'
        flash('Indicator has historical records; it was deactivated to preserve records.','warning')
    else:
        db.session.delete(o); action='Deleted indicator'; flash('Indicator deleted.','success')
    db.session.commit(); audit(action,'indicator',oid)
    return redirect(url_for('categories_admin'))

@app.post('/assignments/<int:tid>/delete')
@admin_required
def delete_assignment(tid):
    x=db.session.get(DelegatedTask,tid) or abort(404)
    label=x.title; db.session.delete(x); db.session.commit()
    audit('Deleted delegated indicator: '+label,'delegated_indicator',tid)
    flash('Delegation deleted.','success')
    return redirect(url_for('assignments'))

@app.route('/export.csv')
@login_required
def export_csv():
    month=request.args.get('month',philippines_today().strftime('%Y-%m'))
    q=TaskLog.query.filter(db.cast(TaskLog.task_date,db.String).like(month+'%')).order_by(TaskLog.task_date,TaskLog.id)
    if current_user.role!='admin': q=q.filter_by(staff_id=current_user.id)
    out=io.StringIO(); w=csv.writer(out); w.writerow(['Date','Staff','Category','Task','Quantity','Status','Priority','Start','End','Details','Issue','Endorsement','Endorsed To'])
    for x in q.all(): w.writerow([x.task_date,x.staff.full_name,x.category.name if x.category else '',x.task_title,x.quantity,x.status,x.priority,x.start_time,x.end_time,x.details,x.issue,x.endorsement,x.endorsed_to])
    resp=make_response('\ufeff'+out.getvalue()); resp.headers['Content-Type']='text/csv; charset=utf-8'; resp.headers['Content-Disposition']=f'attachment; filename=CSSU_Tasks_{month}.csv'; return resp
@app.route('/admin/audit')
@admin_required
def audit_page():
    items = AuditLog.query.order_by(AuditLog.timestamp.desc(), AuditLog.id.desc()).limit(500).all()
    total = AuditLog.query.count()
    return render_template('audit.html', items=items, total=total)

@app.route('/admin/audit/clear', methods=['POST'])
@admin_required
def clear_audit_logs():
    deleted_count = AuditLog.query.count()
    AuditLog.query.delete(synchronize_session=False)
    db.session.commit()
    audit('Cleared '+str(deleted_count)+' audit log entries after Excel export','audit_log_clear',None)
    flash(str(deleted_count)+' audit log entries cleared. The clearing action was retained in the audit history.','success')
    return redirect(url_for('audit_page'))

@app.route('/admin/audit/export.xlsx')
@admin_required
def export_audit_excel():
    records = AuditLog.query.order_by(AuditLog.timestamp.asc(), AuditLog.id.asc()).all()
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Audit Logs'
    headers = ['Log ID', 'Timestamp (UTC)', 'Username', 'User Full Name', 'Action', 'Record Type', 'Record ID']
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='17365D')
        cell.alignment = Alignment(horizontal='center')
    for item in records:
        user = item.user
        sheet.append([item.id, item.timestamp.strftime('%Y-%m-%d %H:%M:%S') if item.timestamp else '', user.username if user else 'system', user.full_name if user else 'System', item.action or '', item.record_type or '', item.record_id if item.record_id is not None else ''])
    sheet.freeze_panes = 'A2'
    sheet.auto_filter.ref = sheet.dimensions
    for index, width in enumerate([12,22,20,28,55,22,14], start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    response = make_response(output.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = 'attachment; filename=CSSU_Audit_Logs.xlsx'
    return response
@app.errorhandler(403)
def forbidden(e): return render_template('error.html',code=403,message='You do not have permission to access this page.'),403
@app.errorhandler(404)
def not_found(e): return render_template('error.html',code=404,message='The requested page was not found.'),404

with app.app_context(): seed()
if __name__=='__main__': app.run(host='0.0.0.0',port=int(os.environ.get('PORT',5000)),debug=False)
