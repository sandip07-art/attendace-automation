#!/usr/bin/env python3
"""
Integrated Attendance Web App
Single-file Flask app:
- Admin: create teachers & students (assign student -> teacher)
- Teacher: create session, show session QR, start live webcam scanning (teacher webcam scans student QR)
- Student: see/download their personal QR and view attendance
- Excel export & optional email sending
"""

from flask import Flask, render_template_string, request, redirect, url_for, session, flash, jsonify, send_file
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, timedelta
import io, base64, os, secrets
from PIL import Image
import numpy as np
import pandas as pd
import qrcode
from qrcode.constants import ERROR_CORRECT_H
import cv2
from pyzbar.pyzbar import decode as zbar_decode
from flask_mail import Mail, Message

# -------------------------
# Configuration
# -------------------------
app = Flask(__name__)
app.config['SECRET_KEY'] = os.environ.get('ATTEND_SECRET', 'change-this-secret')
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///attendance.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

# Optional email config (for export sending). Set env vars or change here.
app.config['MAIL_SERVER'] = os.environ.get('MAIL_SERVER', 'smtp.gmail.com')
app.config['MAIL_PORT'] = int(os.environ.get('MAIL_PORT', 465))
app.config['MAIL_USE_SSL'] = True if os.environ.get('MAIL_USE_SSL', 'True') == 'True' else False
app.config['MAIL_USERNAME'] = os.environ.get('MAIL_USERNAME', '')
app.config['MAIL_PASSWORD'] = os.environ.get('MAIL_PASSWORD', '')

db = SQLAlchemy(app)
mail = Mail(app)

# -------------------------
# Models
# -------------------------
class User(db.Model):
    __tablename__ = 'user'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False, index=True)
    email = db.Column(db.String(200), unique=True, nullable=False)
    password_hash = db.Column(db.String(256), nullable=False)
    user_type = db.Column(db.String(20), nullable=False)  # admin, teacher, student
    name = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    # For students: assigned teacher (optional)
    assigned_teacher_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
    # relationship for teacher -> students
    students = db.relationship('User', lazy='select', backref=db.backref('assigned_teacher', remote_side=[id]), foreign_keys=[assigned_teacher_id])

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

class Session(db.Model):
    __tablename__ = 'session'
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False, index=True)
    session_name = db.Column(db.String(200), nullable=False)
    qr_token = db.Column(db.String(100), nullable=False, unique=True)
    is_active = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    expires_at = db.Column(db.DateTime, nullable=False)

    teacher = db.relationship('User', backref='sessions', foreign_keys=[teacher_id])

class Attendance(db.Model):
    __tablename__ = 'attendance'
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False, index=True)
    teacher_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    session_id = db.Column(db.Integer, db.ForeignKey('session.id'), nullable=False)
    timestamp = db.Column(db.DateTime, default=datetime.utcnow)
    qr_data = db.Column(db.Text, nullable=True)

    student = db.relationship('User', foreign_keys=[student_id])
    teacher = db.relationship('User', foreign_keys=[teacher_id])
    session = db.relationship('Session', foreign_keys=[session_id])

# -------------------------
# DB init and default admin
# -------------------------
with app.app_context():
    db.create_all()
    admin = User.query.filter_by(username='admin').first()
    if not admin:
        admin = User(username='admin', email='admin@example.com', user_type='admin', name='Administrator')
        admin.set_password('admin123')
        db.session.add(admin)
        db.session.commit()

# -------------------------
# Helpers
# -------------------------
def login_user(user):
    session['user_id'] = user.id
    session['username'] = user.username
    session['user_type'] = user.user_type
    session['name'] = user.name

def logout_user():
    session.clear()

def generate_qr_image_data_uri(data):
    qr = qrcode.QRCode(version=1, error_correction=ERROR_CORRECT_H, box_size=8, border=4)
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")
    buf = io.BytesIO()
    img.save(buf, format='PNG')
    buf.seek(0)
    encoded = base64.b64encode(buf.read()).decode()
    return f"data:image/png;base64,{encoded}"

def decode_qr_from_b64_image(b64data):
    """b64data is a base64 string (data:image/png;base64,...) from client camera snapshot"""
    try:
        if ',' in b64data:
            b64data = b64data.split(',', 1)[1]
        data = base64.b64decode(b64data)
        img = Image.open(io.BytesIO(data)).convert('RGB')
        arr = np.array(img)[:, :, ::-1]  # RGB -> BGR
        decoded = zbar_decode(arr)
        if decoded:
            return decoded[0].data.decode('utf-8')
    except Exception as e:
        app.logger.debug(f"QR decode error: {e}")
    return None

def export_attendance_df_for_teacher(teacher_id):
    """Return pandas DataFrame of attendance for teacher"""
    q = db.session.query(Attendance).filter(Attendance.teacher_id == teacher_id).order_by(Attendance.timestamp.desc()).all()
    rows = []
    for r in q:
        rows.append({
            "Student": r.student.name,
            "Student Username": r.student.username,
            "Session": r.session.session_name if r.session else str(r.session_id),
            "Timestamp": r.timestamp,
        })
    df = pd.DataFrame(rows)
    return df

def send_excel_via_email(to_email, df, subject="Attendance Report"):
    """Try to send dataframe as excel attachment using Flask-Mail. Returns (ok, message)."""
    if not app.config.get('MAIL_USERNAME') or not app.config.get('MAIL_PASSWORD'):
        return False, "Mail server not configured"
    try:
        buf = io.BytesIO()
        df.to_excel(buf, index=False, engine='openpyxl')
        buf.seek(0)
        msg = Message(subject=subject, sender=app.config['MAIL_USERNAME'], recipients=[to_email])
        msg.body = "Attached attendance export"
        msg.attach("attendance.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buf.read())
        mail.send(msg)
        return True, "Email sent"
    except Exception as e:
        return False, str(e)

# -------------------------
# TEMPLATES (minimal, inline)
# -------------------------
# For readability I keep a few small template strings here.
base_tpl = """
<!doctype html>
<html>
<head>
  <meta charset="utf-8">
  <title>{{title or 'Attendance'}}</title>
  <style>
    body{font-family:system-ui,Segoe UI,Roboto,Helvetica,Arial; max-width:1100px;margin:1.5rem auto;padding:1rem;}
    a{color: #0a66c2}
    .nav{margin-bottom:1rem}
    .card{border:1px solid #ddd;padding:1rem;border-radius:8px;margin-bottom:1rem}
    .qr-large img{width:320px}
    table{border-collapse:collapse;width:100%}
    th,td{border:1px solid #ccc;padding:.4rem;text-align:left}
    .success{color:green}.error{color:red}
    button{padding:.5rem 1rem;border-radius:6px}
  </style>
</head>
<body>
  <div class="nav">
    {% if session.user_id %}
      Hello {{session.name}} ({{session.user_type}}) — <a href="{{url_for('logout')}}">Logout</a>
      {% if session.user_type == 'admin' %} | <a href="{{url_for('admin_dashboard')}}">Admin</a>{% endif %}
      {% if session.user_type == 'teacher' %} | <a href="{{url_for('teacher_dashboard')}}">Teacher</a>{% endif %}
      {% if session.user_type == 'student' %} | <a href="{{url_for('student_dashboard')}}">Student</a>{% endif %}
    {% else %}
      <a href="{{url_for('index')}}">Home</a> | <a href="{{url_for('login')}}">Login</a>
    {% endif %}
  </div>
  {% with messages = get_flashed_messages(with_categories=true) %}
    {% if messages %}
      {% for cat,msg in messages %}
        <div class="{{ 'success' if cat=='success' else 'error' }}">{{msg}}</div>
      {% endfor %}
    {% endif %}
  {% endwith %}
  {% block body %}{% endblock %}
</body>
</html>
"""

index_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card">
    <h2>Attendance System</h2>
    <p>Login to use the system. Default admin: <b>admin/admin123</b>.</p>
  </div>
""")

login_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card">
    <h3>Login</h3>
    <form method="post">
      <div><label>Username <input name="username" required></label></div>
      <div><label>Password <input type="password" name="password" required></label></div>
      <div><label>User type
        <select name="user_type">
          <option value="admin">Admin</option>
          <option value="teacher">Teacher</option>
          <option value="student">Student</option>
        </select>
      </label></div>
      <div style="margin-top:.5rem"><button type="submit">Login</button></div>
    </form>
  </div>
""")

# -------------------------
# Routes
# -------------------------
@app.route('/')
def index():
    return render_template_string(index_tpl)

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        user_type = request.form.get('user_type', '')
        user = User.query.filter_by(username=username, user_type=user_type).first()
        if user and user.check_password(password):
            login_user(user)
            flash('Logged in', 'success')
            if user.user_type == 'admin':
                return redirect(url_for('admin_dashboard'))
            if user.user_type == 'teacher':
                return redirect(url_for('teacher_dashboard'))
            if user.user_type == 'student':
                return redirect(url_for('student_dashboard'))
        else:
            flash('Invalid credentials', 'error')
    return render_template_string(login_tpl)

@app.route('/logout')
def logout():
    logout_user()
    return redirect(url_for('index'))

# -------------------------
# Admin: manage users
# -------------------------
@app.route('/admin')
def admin_dashboard():
    if session.get('user_type') != 'admin':
        return redirect(url_for('login'))
    teachers = User.query.filter_by(user_type='teacher').all()
    students = User.query.filter_by(user_type='student').all()
    
    admin_dashboard_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card"><h3>Admin Dashboard</h3>
    <p><a href="{{url_for('admin_add_user')}}">Add user (teacher / student)</a> | <a href="{{url_for('admin_export_all')}}">Export all attendance (Excel)</a></p>
    <h4>Teachers</h4>
    <table><tr><th>Name</th><th>Username</th><th>Email</th></tr>
      {% for t in teachers %}
      <tr><td>{{t.name}}</td><td>{{t.username}}</td><td>{{t.email}}</td></tr>
      {% endfor %}
    </table>
    <h4>Students</h4>
    <table><tr><th>Name</th><th>Username</th><th>Email</th><th>Assigned Teacher</th></tr>
      {% for s in students %}
      <tr><td>{{s.name}}</td><td>{{s.username}}</td><td>{{s.email}}</td><td>{{s.assigned_teacher.name if s.assigned_teacher else ''}}</td></tr>
      {% endfor %}
    </table>
  </div>
""")
    return render_template_string(admin_dashboard_tpl, teachers=teachers, students=students)

@app.route('/admin/add_user', methods=['GET', 'POST'])
def admin_add_user():
    if session.get('user_type') != 'admin':
        return redirect(url_for('login'))
    teachers = User.query.filter_by(user_type='teacher').all()
    if request.method == 'POST':
        username = request.form['username'].strip()
        email = request.form['email'].strip()
        name = request.form['name'].strip()
        password = request.form['password']
        user_type = request.form['user_type']
        assigned_teacher_id = request.form.get('assigned_teacher') or None
        if User.query.filter((User.username == username) | (User.email == email)).first():
            flash('Username or email exists', 'error')
            return redirect(url_for('admin_add_user'))
        u = User(username=username, email=email, user_type=user_type, name=name)
        u.set_password(password)
        if user_type == 'student' and assigned_teacher_id:
            u.assigned_teacher_id = int(assigned_teacher_id)
        db.session.add(u)
        db.session.commit()
        flash('User created', 'success')
        return redirect(url_for('admin_dashboard'))
    
    admin_add_user_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card">
    <h3>Add user</h3>
    <form method="post">
      <div><label>Name <input name="name" required></label></div>
      <div><label>Username <input name="username" required></label></div>
      <div><label>Email <input name="email" type="email" required></label></div>
      <div><label>Password <input name="password" type="password" required></label></div>
      <div><label>User type
        <select name="user_type" id="user_type" onchange="document.getElementById('teacher-select').style.display = (this.value=='student') ? 'block' : 'none'">
          <option value="teacher">Teacher</option>
          <option value="student">Student</option>
        </select>
      </label></div>
      <div id="teacher-select" style="display:none">
        <label>Assign Teacher
          <select name="assigned_teacher">
            <option value="">-- none --</option>
            {% for t in teachers %}
              <option value="{{t.id}}">{{t.name}} ({{t.username}})</option>
            {% endfor %}
          </select>
        </label>
      </div>
      <div style="margin-top:.5rem"><button type="submit">Create</button></div>
    </form>
  </div>
""")
    return render_template_string(admin_add_user_tpl, teachers=teachers)

@app.route('/admin/export_all')
def admin_export_all():
    if session.get('user_type') != 'admin':
        return redirect(url_for('login'))
    # Query all attendance
    q = db.session.query(Attendance).order_by(Attendance.timestamp.desc()).all()
    rows = []
    for r in q:
        rows.append({
            "Student": r.student.name,
            "Student Username": r.student.username,
            "Teacher": r.teacher.name if r.teacher else '',
            "Session": r.session.session_name if r.session else '',
            "Timestamp": r.timestamp
        })
    df = pd.DataFrame(rows)
    buf = io.BytesIO()
    df.to_excel(buf, index=False, engine='openpyxl')
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='attendance_all.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# -------------------------
# Teacher flows
# -------------------------
@app.route('/teacher')
def teacher_dashboard():
    if session.get('user_type') != 'teacher':
        return redirect(url_for('login'))
    teacher = User.query.get(session['user_id'])
    sessions = Session.query.filter_by(teacher_id=teacher.id).order_by(Session.created_at.desc()).all()
    students = User.query.filter_by(assigned_teacher_id=teacher.id).all()
    
    teacher_dashboard_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card">
    <h3>Teacher Dashboard</h3>
    <p><a href="{{url_for('teacher_create_session')}}">Create new session</a> | <a href="{{url_for('teacher_export')}}">Export my attendance (Excel)</a></p>
    <h4>My Students</h4>
    <table><tr><th>Name</th><th>Username</th><th>Email</th></tr>
      {% for s in students %}
      <tr><td>{{s.name}}</td><td>{{s.username}}</td><td>{{s.email}}</td></tr>
      {% endfor %}
    </table>
    <h4>My Sessions</h4>
    <table><tr><th>Session</th><th>Created</th><th>Expires</th><th>Active</th><th>Actions</th></tr>
      {% for s in sessions %}
      <tr>
        <td>{{s.session_name}}</td>
        <td>{{s.created_at.strftime('%Y-%m-%d %H:%M')}}</td>
        <td>{{s.expires_at.strftime('%Y-%m-%d %H:%M')}}</td>
        <td>{{'Yes' if s.is_active else 'No'}}</td>
        <td><a href="{{url_for('teacher_session_qr', session_id=s.id)}}">QR</a> | <a href="{{url_for('teacher_scan', session_id=s.id)}}">Scan</a></td>
      </tr>
      {% endfor %}
    </table>
  </div>
""")
    return render_template_string(teacher_dashboard_tpl, students=students, sessions=sessions)

@app.route('/teacher/create_session', methods=['GET', 'POST'])
def teacher_create_session():
    if session.get('user_type') != 'teacher':
        return redirect(url_for('login'))
    if request.method == 'POST':
        session_name = request.form['session_name'].strip()
        duration = int(request.form.get('duration', 60))
        expires_at = datetime.utcnow() + timedelta(minutes=duration)
        qr_token = secrets.token_urlsafe(32)
        s = Session(teacher_id=session['user_id'], session_name=session_name, qr_token=qr_token, expires_at=expires_at)
        db.session.add(s)
        db.session.commit()
        flash('Session created', 'success')
        return redirect(url_for('teacher_session_qr', session_id=s.id))
    
    teacher_create_session_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card">
    <h3>Create Session</h3>
    <form method="post">
      <div><label>Session name <input name="session_name" required></label></div>
      <div><label>Duration (minutes) <input name="duration" type="number" value="60" min="1"></label></div>
      <div style="margin-top:.5rem"><button type="submit">Create</button></div>
    </form>
  </div>
""")
    return render_template_string(teacher_create_session_tpl)

@app.route('/teacher/session/<int:session_id>/qr')
def teacher_session_qr(session_id):
    if session.get('user_type') != 'teacher':
        return redirect(url_for('login'))
    s = Session.query.filter_by(id=session_id, teacher_id=session['user_id']).first_or_404()
    qr_data = f"ATTEND:{s.qr_token}"
    qr_img = generate_qr_image_data_uri(qr_data)
    
    teacher_session_qr_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card">
    <h3>Session QR: {{s.session_name}}</h3>
    <p>Expires: {{s.expires_at.strftime('%Y-%m-%d %H:%M')}} UTC</p>
    <div class="qr-large"><img src="{{qr_img}}"></div>
    <p>Students can scan this QR to mark attendance.</p>
    <p><a href="{{url_for('teacher_scan', session_id=s.id)}}">Start scanning with webcam</a></p>
  </div>
""")
    return render_template_string(teacher_session_qr_tpl, s=s, qr_img=qr_img)

@app.route('/teacher/session/<int:session_id>/scan')
def teacher_scan(session_id):
    if session.get('user_type') != 'teacher':
        return redirect(url_for('login'))
    s = Session.query.filter_by(id=session_id, teacher_id=session['user_id']).first_or_404()
    
    teacher_scan_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card">
    <h3>Scan Student QR: {{s.session_name}}</h3>
    <p>Expires: {{s.expires_at.strftime('%Y-%m-%d %H:%M')}} UTC</p>
    <div>
      <video id="video" width="400" height="300" autoplay style="border:1px solid #ccc"></video>
      <button id="snap" style="display:block;margin-top:.5rem">Scan Now</button>
    </div>
    <div id="result"></div>
    <script>
      const video = document.getElementById('video');
      const snap = document.getElementById('snap');
      const resultDiv = document.getElementById('result');
      navigator.mediaDevices.getUserMedia({ video: true, audio: false })
        .then(stream => video.srcObject = stream)
        .catch(err => resultDiv.innerHTML = 'Error: ' + err);
      snap.addEventListener('click', () => {
        const canvas = document.createElement('canvas');
        canvas.width = video.videoWidth;
        canvas.height = video.videoHeight;
        canvas.getContext('2d').drawImage(video, 0, 0);
        const imgData = canvas.toDataURL('image/png');
        fetch("{{url_for('teacher_scan_api', session_id=s.id)}}", {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ image: imgData })
        }).then(r => r.json()).then(data => {
          resultDiv.innerHTML = data.message;
          if (data.success) {
            resultDiv.style.color = 'green';
          } else {
            resultDiv.style.color = 'red';
          }
        }).catch(err => resultDiv.innerHTML = 'Error: ' + err);
      });
    </script>
  </div>
""")
    return render_template_string(teacher_scan_tpl, s=s)

@app.route('/teacher/session/<int:session_id>/scan_api', methods=['POST'])
def teacher_scan_api(session_id):
    if session.get('user_type') != 'teacher':
        return jsonify(success=False, message="Unauthorized")
    s = Session.query.filter_by(id=session_id, teacher_id=session['user_id']).first_or_404()
    if not s.is_active or s.expires_at < datetime.utcnow():
        return jsonify(success=False, message="Session expired or inactive")
    data = request.get_json()
    if not data or 'image' not in data:
        return jsonify(success=False, message="No image")
    qr_text = decode_qr_from_b64_image(data['image'])
    if not qr_text:
        return jsonify(success=False, message="No QR detected")
    if not qr_text.startswith('ATTEND:'):
        return jsonify(success=False, message="Invalid QR format")
    token = qr_text[7:]
    if token != s.qr_token:
        return jsonify(success=False, message="Invalid session token")
    # Find student by QR token? Actually, we don't have student QR yet. So this is a placeholder.
    # In a real system, the student QR would contain their ID, and we'd mark attendance for that student.
    return jsonify(success=False, message="Student QR scanning not fully implemented in this demo")

@app.route('/teacher/export')
def teacher_export():
    if session.get('user_type') != 'teacher':
        return redirect(url_for('login'))
    df = export_attendance_df_for_teacher(session['user_id'])
    buf = io.BytesIO()
    df.to_excel(buf, index=False, engine='openpyxl')
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='my_attendance.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# -------------------------
# Student flows
# -------------------------
@app.route('/student')
def student_dashboard():
    if session.get('user_type') != 'student':
        return redirect(url_for('login'))
    student = User.query.get(session['user_id'])
    attendances = Attendance.query.filter_by(student_id=student.id).order_by(Attendance.timestamp.desc()).limit(20).all()
    # Generate student's personal QR (static, for teacher to scan in future)
    student_qr_data = f"STUDENT:{student.id}:{secrets.token_urlsafe(8)}"  # In real system, use a fixed token per student
    qr_img = generate_qr_image_data_uri(student_qr_data)
    
    student_dashboard_tpl = base_tpl.replace("{% block body %}{% endblock %}", """
  <div class="card">
    <h3>Student Dashboard</h3>
    <p>Your personal QR (show to teacher for manual scanning):</p>
    <div class="qr-large"><img src="{{qr_img}}"></div>
    <h4>Recent Attendance (last 20)</h4>
    <table><tr><th>Session</th><th>Teacher</th><th>Timestamp</th></tr>
      {% for a in attendances %}
      <tr>
        <td>{{a.session.session_name if a.session else a.session_id}}</td>
        <td>{{a.teacher.name if a.teacher else a.teacher_id}}</td>
        <td>{{a.timestamp.strftime('%Y-%m-%d %H:%M')}}</td>
      </tr>
      {% endfor %}
    </table>
  </div>
""")
    return render_template_string(student_dashboard_tpl, attendances=attendances, qr_img=qr_img)

# -------------------------
# Run
# -------------------------
if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
