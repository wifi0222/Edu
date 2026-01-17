from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, make_response, stream_with_context, send_from_directory
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime
from sqlalchemy import or_, func, and_
from io import BytesIO
import os
from functools import wraps
from werkzeug.utils import secure_filename
import csv
import shutil
import subprocess
import tempfile
from werkzeug.security import generate_password_hash, check_password_hash
import openpyxl
import secrets

app = Flask(__name__)
# 生成32位随机密钥（字母+数字），重启后自动变化
random_secret_key = secrets.token_hex(16)  # 16字节=32位十六进制字符串
app.secret_key = random_secret_key

# ==========================================
# 1. 数据库配置
# ==========================================
app.config['SQLALCHEMY_DATABASE_URI'] = 'mysql+pymysql://root:20040222@localhost/edu_platform?charset=utf8'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['SQLALCHEMY_ENGINE_OPTIONS'] = {"connect_args": {"charset": "utf8"}}
db = SQLAlchemy(app)
BASE_DIR = os.path.abspath(os.path.dirname(__file__))

UPLOAD_ASSIGNMENT_FOLDER = os.path.join(
    BASE_DIR, 'static', 'uploads', 'assignments'
)

app.config['UPLOAD_ASSIGNMENT_FOLDER'] = UPLOAD_ASSIGNMENT_FOLDER



# ==========================================
# 2. 数据模型定义
# ==========================================

class User(db.Model):
    __tablename__ = 'users'
    id = db.Column(db.BigInteger, primary_key=True)
    username = db.Column(db.String(50), nullable=False)
    password = db.Column(db.String(255), nullable=False)
    role = db.Column(db.Enum('admin', 'teacher', 'student'), nullable=False)
    department = db.Column(db.String(100))
    avatar = db.Column(db.String(255))
    email = db.Column(db.String(100))
    status = db.Column(db.SmallInteger, default=1)  # 0:禁用, 1:启用, 2:待审核
    created_at = db.Column(db.DateTime, default=datetime.now)
    def __repr__(self):
        return f'<Class {self.id} - {self.class_name}>'


class Class(db.Model):
    __tablename__ = 'classes'
    id = db.Column(db.Integer, autoincrement=True, primary_key=True)
    class_name = db.Column(db.String(100), nullable=False)
    grade = db.Column(db.String(20))
    major = db.Column(db.String(100))
    head_teacher_id = db.Column(db.BigInteger)
    create_time = db.Column(db.DateTime, default=datetime.now)


class ClassStudent(db.Model):
    __tablename__ = 'class_students'
    class_id = db.Column(db.Integer, db.ForeignKey('classes.id'), primary_key=True)
    student_id = db.Column(db.BigInteger, db.ForeignKey('users.id'), primary_key=True)

    def __repr__(self):
        return f'<ClassStudent class:{self.class_id} student:{self.student_id}>'


class Course(db.Model):
    __tablename__ = 'courses'
    id = db.Column(db.Integer, primary_key=True)
    course_name = db.Column(db.String(100))
    #teacher_id = db.Column(db.BigInteger)
    credits = db.Column(db.Numeric(3, 1), default=0.0)
    description = db.Column(db.Text)
    syllabus = db.Column(db.Text)
    status = db.Column(db.Integer, default=0)  # 0:未开始, 1:进行中, 2:已结束, 3:下架

    teacher_id = db.Column(db.BigInteger, db.ForeignKey('users.id'))  # 添加外键

    teacher = db.relationship('User', backref='taught_courses')
    classes = db.relationship('Class', secondary='class_courses', backref='courses')

    def __repr__(self):
        return f'<Course {self.id} - {self.course_name}>'



class ClassCourse(db.Model):
    __tablename__ = 'class_courses'
    class_id = db.Column(db.Integer, db.ForeignKey('classes.id'), primary_key=True)
    course_id = db.Column(db.Integer, db.ForeignKey('courses.id'), primary_key=True)

    def __repr__(self):
        return f'<ClassCourse class:{self.class_id} course:{self.course_id}>'

class QuestionType(db.Model):
    __tablename__ = 'question_types'
    id = db.Column(db.Integer, primary_key=True)
    course_id = db.Column(db.Integer)
    type_name = db.Column(db.String(50))


class Question(db.Model):
    __tablename__ = 'questions'
    id = db.Column(db.BigInteger, primary_key=True)
    course_id = db.Column(db.Integer)
    type_id = db.Column(db.Integer)
    content = db.Column(db.Text)
    options = db.Column(db.Text)
    answer = db.Column(db.Text)
    analysis = db.Column(db.Text)
    difficulty = db.Column(db.Integer)
    knowledge_point = db.Column(db.String(255))


class Exam(db.Model):
    __tablename__ = 'exams'
    id = db.Column(db.Integer, primary_key=True)
    course_id = db.Column(db.Integer)
    title = db.Column(db.String(200))
    start_time = db.Column(db.DateTime)
    end_time = db.Column(db.DateTime)
    duration = db.Column(db.Integer)


class ExamQuestion(db.Model):
    __tablename__ = 'exam_questions'
    exam_id = db.Column(db.Integer, primary_key=True)
    question_id = db.Column(db.BigInteger, primary_key=True)
    score = db.Column(db.Integer)


class ExamClass(db.Model):
    __tablename__ = 'exam_classes'
    exam_id = db.Column(db.Integer, primary_key=True)
    class_id = db.Column(db.Integer, primary_key=True)


class ExamSubmission(db.Model):
    __tablename__ = 'exam_submissions'
    id = db.Column(db.BigInteger, primary_key=True)
    exam_id = db.Column(db.Integer)
    student_id = db.Column(db.BigInteger)
    total_score = db.Column(db.Integer)
    submit_time = db.Column(db.DateTime)


class ExamAnswer(db.Model):
    __tablename__ = 'exam_answers'
    id = db.Column(db.BigInteger, primary_key=True)
    exam_id = db.Column(db.Integer)
    student_id = db.Column(db.BigInteger)
    submission_id = db.Column(db.BigInteger)
    question_id = db.Column(db.BigInteger)
    student_answer = db.Column(db.Text)
    is_correct = db.Column(db.Integer)


class Assignment(db.Model):
    __tablename__ = 'assignments'
    id = db.Column(db.Integer, primary_key=True)
    course_id = db.Column(db.Integer)
    class_id = db.Column(db.Integer)
    title = db.Column(db.String(200))
    requirements = db.Column(db.Text)
    attachment_url = db.Column(db.String(255))
    deadline = db.Column(db.DateTime)
    status = db.Column(db.Integer)


class AssignmentSubmission(db.Model):
    __tablename__ = 'assignment_submissions'
    id = db.Column(db.BigInteger, primary_key=True)
    assignment_id = db.Column(db.Integer)
    student_id = db.Column(db.BigInteger)
    content = db.Column(db.Text)
    attachment_url = db.Column(db.String(255))
    submit_time = db.Column(db.DateTime)
    score = db.Column(db.Integer)
    comment = db.Column(db.Text)
    status = db.Column(db.Integer)

class Lab(db.Model):
    __tablename__ = 'labs'
    id = db.Column(db.Integer, primary_key=True)
    course_id = db.Column(db.Integer)
    title = db.Column(db.String(200))
    lab_type = db.Column(db.String(50))
    requirements = db.Column(db.Text)
    steps = db.Column(db.Text)
    attachment_url = db.Column(db.String(255))
    template_code = db.Column(db.Text)
    language = db.Column(db.String(20))
    time_limit = db.Column(db.Integer)
    memory_limit = db.Column(db.Integer)
    deadline = db.Column(db.DateTime)
    class_id = db.Column(db.Integer)


class LabSubmission(db.Model):
    __tablename__ = 'lab_submissions'
    id = db.Column(db.BigInteger, primary_key=True)
    lab_id = db.Column(db.Integer)
    student_id = db.Column(db.BigInteger)
    code = db.Column(db.Text)
    attachment_url = db.Column(db.String(255))
    score = db.Column(db.Integer)
    comment = db.Column(db.Text)
    submit_time = db.Column(db.DateTime)


class AISession(db.Model):
    __tablename__ = 'ai_sessions'
    id = db.Column(db.BigInteger, primary_key=True)
    student_id = db.Column(db.BigInteger)
    ref_type = db.Column(db.Integer) # 1:作业
    ref_id = db.Column(db.BigInteger)
    session_title = db.Column(db.String(255))
    created_at = db.Column(db.DateTime, default=datetime.now)

class AIMessage(db.Model):
    __tablename__ = 'ai_messages'
    id = db.Column(db.BigInteger, primary_key=True)
    session_id = db.Column(db.BigInteger, db.ForeignKey('ai_sessions.id'))
    sender_role = db.Column(db.String(50))
    content = db.Column(db.Text)           # 对应 LONGTEXT
    reasoning_content = db.Column(db.Text) # 【新增】存思考过程
    created_at = db.Column(db.DateTime, default=datetime.now)

# ==========================================
# 3. 核心工具函数
# ==========================================

def verify_password(plain_pwd, stored_pwd):
    """验证密码：明文密码 vs 数据库哈希密码"""
    return check_password_hash(stored_pwd, plain_pwd)


def init_admin():
    with app.app_context():
        admin = User.query.filter_by(id=0).first()
        if not admin:
            # 加密默认密码123456
            hashed_pwd = generate_password_hash('123456')
            admin = User(
                id=0,
                username='admin',
                password=hashed_pwd,  # 存储哈希值
                role='admin',
                department='系统管理部',
                email='admin@edu.com',
                status=1
            )
            db.session.add(admin)
            db.session.commit()

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash('请先登录', 'danger')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

# ==========================================
# 个人信息
# ==========================================

@app.route('/profile')
def profile():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    user_id = session['user_id']
    role = session.get('role')

    # 假设你的用户模型是 User，主键是 id
    user = User.query.get(user_id)

    if not user:
        flash('未找到用户信息', 'error')
        return redirect(url_for('index'))

    # 如果是学生，可能需要查询班级名称（如果班级是外键关联的）
    class_name = "未分配"
    if role == 'student' and hasattr(user, 'class_id') and user.class_id:
        # 假设有个 Class 模型
        student_class = Class.query.get(user.class_id)
        if student_class:
            class_name = student_class.class_name

    return render_template('profile.html', user=user, role=role, class_name=class_name)

# ==========================================
# 4. 登录与密码管理 (修复了 BuildError)
# ==========================================

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        login_input = request.form.get('user_id')
        password = request.form.get('password')
        role = request.form.get('role')

        user = User.query.filter(or_(User.id == login_input, User.username == login_input), User.role == role).first()

        if not user:
            flash('账号不存在或角色错误', 'danger')
            return render_template('login.html')

        if user.status == 0:
            flash('账号已禁用', 'danger')
        elif user.status == 2:
            flash('账号待审核/重置中', 'warning')
        elif verify_password(password, user.password):
            session.clear()
            session['user_id'] = str(user.id)
            session['username'] = user.username
            session['role'] = user.role
            if role == 'admin': return redirect(url_for('admin_user_manage'))
            if role == 'teacher': return redirect(url_for('teacherclass'))
            return redirect(url_for('dashboard_student'))
        else:
            flash('密码错误', 'danger')

    return render_template('login.html')


# 学生/教师修改密码接口
@app.route('/change-password', methods=['GET', 'POST'])
def change_password():
    if request.method == 'POST':
        # 1. 安全性修正：从 session 获取当前登录用户的 ID，而不是从 form 获取
        user_id = session.get('user_id')
        if not user_id:
            user_id = request.form.get('user_id')

        old_pwd = request.form.get('old_pwd')
        new_pwd = request.form.get('new_pwd')
        confirm_pwd = request.form.get('confirm_pwd')

        # 2. 基础非空校验
        if not all([old_pwd, new_pwd, confirm_pwd]):
            return jsonify({'error': '请填写所有必填项'})

        user = User.query.get(user_id)
        if not user:
            return jsonify({'error': '用户不存在'})

        # 3. 校验原密码是否正确（使用加密验证）
        if not verify_password(old_pwd, user.password):
            return jsonify({'error': '原密码错误'})

        # 4. 校验新密码长度 (必须大于6位)
        if len(new_pwd) < 6:
            return jsonify({'error': '新密码长度必须大于6位'})

        # 5. 校验新旧密码是否相同
        if old_pwd == new_pwd:
            return jsonify({'error': '新密码不能与原密码相同'})

        # 6. 校验两次新密码是否一致
        if new_pwd != confirm_pwd:
            return jsonify({'error': '两次输入的新密码不一致'})

        # 7. 加密新密码并更新
        hashed_new_pwd = generate_password_hash(new_pwd)
        user.password = hashed_new_pwd

        try:
            db.session.commit()
            return jsonify({'success': '密码修改成功'})
        except Exception as e:
            db.session.rollback()
            return jsonify({'error': '数据库保存失败'})

    # GET 请求返回页面
    user = User.query.get(session.get('user_id')) if 'user_id' in session else None
    return render_template('profile.html', user=user)

# 管理员修改密码功能
@app.route('/admin/change-password', methods=['GET', 'POST'])
def admin_change_password():
    # 必须是管理员
    if session.get('role') != 'admin':
        return redirect(url_for('login'))

    # ===== GET：打开页面 =====
    if request.method == 'GET':
        return render_template('admin/change_password.html')

    # ===== POST：修改密码（AJAX）=====
    old_pwd = request.form.get('old_pwd')
    new_pwd = request.form.get('new_pwd')
    confirm_pwd = request.form.get('confirm_pwd')

    if not all([old_pwd, new_pwd, confirm_pwd]):
        return jsonify({'code': 400, 'msg': '请填写完整信息'})

    if new_pwd != confirm_pwd:
        return jsonify({'code': 400, 'msg': '两次输入的密码不一致！'})

    if len(new_pwd) < 6:
        return jsonify({'code': 400, 'msg': '密码至少6位'})

    user = User.query.get(session['user_id'])

    # 验证原密码（加密验证）
    if not verify_password(old_pwd, user.password):
        return jsonify({'code': 400, 'msg': '原密码输入错误！'})

    if old_pwd == new_pwd:
        return jsonify({'code': 400, 'msg': '不能与原密码相同！'})

    # 加密新密码
    hashed_new_pwd = generate_password_hash(new_pwd)
    user.password = hashed_new_pwd
    try:
        db.session.commit()
        return jsonify({'code': 200, 'msg': '已成功修改密码！'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'code': 500, 'msg': '修改失败'})

@app.route('/forgot-password', methods=['POST'])
def forgot_password():
    user_id = request.form.get('user_id')
    email = request.form.get('email')

    user = User.query.filter_by(id=user_id, email=email).first()

    if user:
        user.status = 2
        db.session.commit()
        flash('重置申请已提交', 'success')  # 使用 Flask 的 flash 消息
        return jsonify({'success': '重置申请已提交'})  # 返回成功响应
    else:
        flash('账号与邮箱不匹配', 'danger')  # 使用 Flask 的 flash 消息
        return jsonify({'error': '账号与邮箱不匹配'})  # 返回错误响应

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


@app.route('/dashboard_student')
def dashboard_student():
    # 1. 权限校验
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # 防止教师误入学生后台
    if session.get('role') != 'student':
        return redirect(url_for('login'))

    student_id = session['user_id']
    now = datetime.now()

    # 2. 获取学生所在的班级ID列表
    # 这一步是核心，后续的课程、考试、作业都基于班级筛选
    student_classes = ClassStudent.query.filter_by(student_id=student_id).all()
    class_ids = [sc.class_id for sc in student_classes]

    # 如果学生还没加入任何班级，直接返回空数据
    if not class_ids:
        return render_template('dashboard_student.html',
                               courses=[],
                               pending_exam_count=0,
                               pending_assignment_count=0,
                               datetime=datetime)

    # 3. 获取已修课程列表
    # 逻辑：课程 -> 班级课程关联表 -> 筛选班级ID在学生班级列表中
    courses = db.session.query(Course) \
        .join(ClassCourse, Course.id == ClassCourse.course_id) \
        .filter(ClassCourse.class_id.in_(class_ids)) \
        .distinct().all()

    # 预加载教师信息（避免模板中循环查询数据库）
    for course in courses:
        course.teacher = User.query.get(course.teacher_id)

    # 4. 统计待参加考试 (未过期 且 未提交)
    # 4.1 获取该学生已提交的考试ID
    submitted_exam_ids = db.session.query(ExamSubmission.exam_id) \
        .filter(ExamSubmission.student_id == student_id)

    # 4.2 查询：(关联了我的班级) AND (结束时间 > 现在) AND (ID不在已提交列表中)
    pending_exam_count = db.session.query(Exam) \
        .join(ExamClass, Exam.id == ExamClass.exam_id) \
        .filter(ExamClass.class_id.in_(class_ids)) \
        .filter(Exam.end_time > now) \
        .filter(Exam.id.notin_(submitted_exam_ids)) \
        .distinct().count()

    # 5. 统计待提交作业 (未截止 且 未提交)
    # 5.1 获取该学生已提交的作业ID
    submitted_assignment_ids = db.session.query(AssignmentSubmission.assignment_id) \
        .filter(AssignmentSubmission.student_id == student_id)

    # 5.2 查询：(布置给我的班级) AND (截止时间 > 现在) AND (ID不在已提交列表中)
    pending_assignment_count = db.session.query(Assignment) \
        .filter(Assignment.class_id.in_(class_ids)) \
        .filter(Assignment.deadline > now) \
        .filter(Assignment.id.notin_(submitted_assignment_ids)) \
        .count()

    return render_template('dashboard_student.html',
                           courses=courses,
                           pending_exam_count=pending_exam_count,
                           pending_assignment_count=pending_assignment_count,
                           datetime=datetime)
# -----------------管理员部分-----------------
@app.route('/admin/user-manage')
def admin_user_manage():
    if session.get('role') != 'admin':
        return redirect(url_for('login'))

    current_role = request.args.get('role', 'student')
    if current_role not in ['student', 'teacher']:
        current_role = 'student'

    users = User.query.filter_by(role=current_role).order_by(User.id).all()
    status_map = {0: '禁用', 1: '启用', 2: '待审核'}

    return render_template('admin/user_manage.html',
                           users=users,
                           current_role=current_role,
                           status_map=status_map,
                           classes=Class.query.all())  # 传递班级列表给前端，用于批量导入

@app.route('/admin/user/<user_id>')
def admin_user_detail(user_id):
    if session.get('role') != 'admin':
        return redirect(url_for('login'))

    user = User.query.get(user_id)
    if not user:
        return jsonify({'code': 404, 'msg': '用户不存在'})

    status_map = {0: '禁用', 1: '启用', 2: '待审核'}
    return render_template('admin/user_detail.html', user=user, status_map=status_map)


# 新建用户账号功能
@app.route('/admin/user/add', methods=['POST'])
def admin_add_user():
    if session.get('role') != 'admin':
        return jsonify({'code': 403, 'msg': '无权限'})

    data = request.form
    user_id = data.get('user_id')
    username = data.get('username')
    role = data.get('role')
    department = data.get('department')
    email = data.get('email')
    status = int(data.get('status', 2))

    # 验证参数
    if not all([user_id, username, role]):
        return jsonify({'code': 400, 'msg': '请填写必填信息'})
    if role == 'teacher' and not department:
        return jsonify({'code': 400, 'msg': '教师需填写所属部门'})
    if User.query.filter_by(id=user_id).first():
        return jsonify({'code': 400, 'msg': '用户ID已存在'})

    # 加密默认密码123456
    hashed_pwd = generate_password_hash('123456')
    # 新增用户（存储哈希密码）
    new_user = User(
        id=user_id,
        username=username,
        password=hashed_pwd,  # 替换明文
        role=role,
        department=department,
        email=email,
        status=status
    )

    try:
        db.session.add(new_user)
        db.session.commit()
        return jsonify({'code': 200, 'msg': '新增成功（默认密码：123456）'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'code': 500, 'msg': f'新增失败：{str(e)}'})

# 修改个人用户信息功能
@app.route('/admin/user/edit/<user_id>', methods=['POST'])
def admin_edit_user(user_id):
    if session.get('role') != 'admin':
        return jsonify({'code': 403, 'msg': '无权限'})

    user = User.query.get(user_id)
    if not user:
        return jsonify({'code': 404, 'msg': '用户不存在'})

    data = request.form
    user.username = data.get('username', user.username)
    user.department = data.get('department', user.department)
    user.email = data.get('email', user.email)
    user.status = int(data.get('status', user.status))
    user.avatar = data.get('avatar', user.avatar)

    try:
        db.session.commit()
        return jsonify({'code': 200, 'msg': '编辑成功'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'code': 500, 'msg': f'编辑失败：{str(e)}'})


# 重置用户初始密码功能
@app.route('/admin/user/reset-pwd/<user_id>', methods=['POST'])
def admin_reset_pwd(user_id):
    if session.get('role') != 'admin':
        return jsonify({'code': 403, 'msg': '无权限'})

    user = User.query.get(user_id)
    if not user:
        return jsonify({'code': 404, 'msg': '用户不存在'})

    # 加密重置密码123456
    hashed_pwd = generate_password_hash('123456')
    user.password = hashed_pwd  # 存储哈希值
    try:
        db.session.commit()
        return jsonify({'code': 200, 'msg': '密码重置为123456'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'code': 500, 'msg': f'重置失败：{str(e)}'})

# 删除用户功能
@app.route('/admin/user/delete/<user_id>', methods=['POST'])
def admin_delete_user(user_id):
    if session.get('role') != 'admin':
        return jsonify({'code': 403, 'msg': '无权限'})
    if user_id == '000000':
        return jsonify({'code': 400, 'msg': '不能删除管理员'})

    user = User.query.get(user_id)
    if not user:
        return jsonify({'code': 404, 'msg': '用户不存在'})

    try:
        # 删除关联数据
        if user.role == 'student':
            ClassStudent.query.filter_by(student_id=user_id).delete()
        db.session.delete(user)
        db.session.commit()
        return jsonify({'code': 200, 'msg': '删除成功'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'code': 500, 'msg': f'删除失败：{str(e)}'})


# 表格批量导入学生账号功能
@app.route('/admin/user/batch-import', methods=['POST'])
def admin_batch_import():
    """批量导入学生"""
    if session.get('role') != 'admin':
        return jsonify({'code': 403, 'msg': '无权限'})

    file = request.files.get('student_file')

    if not file:
        return jsonify({'code': 400, 'msg': '请选择文件'})
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'code': 400, 'msg': '仅支持Excel文件'})

    try:
        wb = openpyxl.load_workbook(BytesIO(file.read()))
        ws = wb.active
        headers = [cell.value for cell in ws[1]]
        required_headers = ['学号', '姓名', '部门', '邮箱']

        if not all(h in headers for h in required_headers):
            return jsonify({'code': 400, 'msg': '表头需包含：学号、姓名、部门、邮箱'})

        success_count = 0
        fail_msg = []
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            data = dict(zip(headers, row))
            student_id = data.get('学号')
            username = data.get('姓名')

            if not student_id or not username:
                fail_msg.append(f'第{row_idx}行：学号/姓名为空')
                continue
            if User.query.filter_by(id=student_id).first():
                fail_msg.append(f'第{row_idx}行：学号{student_id}已存在')
                continue

            # 加密默认密码123456
            hashed_pwd = generate_password_hash('123456')
            # 批量导入学生（存储哈希密码）
            student = User(
                id=student_id,
                username=username,
                password=hashed_pwd,  # 替换明文
                role='student',
                department=data.get('部门'),
                email=data.get('邮箱'),
                status=1
            )
            db.session.add(student)
            success_count += 1

        db.session.commit()
        return jsonify({
            'code': 200,
            'msg': f'成功导入{success_count}条，失败{len(fail_msg)}条（默认密码：123456）',
            'fail_msg': fail_msg
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'code': 500, 'msg': f'导入失败：{str(e)}'})

# 表格导出学生账号功能
@app.route('/admin/user/export', methods=['GET'])
def admin_user_export():
    if session.get('role') != 'admin':
        return jsonify({'code': 403, 'msg': '无权限'})

    role = request.args.get('role', 'student')
    users = User.query.filter_by(role=role).all()
    if not users:
        return jsonify({'code': 400, 'msg': '无数据'})

    # 生成Excel（移除明文密码列）
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f'{role}列表'
    # 移除密码列
    headers = ['学号/工号', '姓名', '角色', '部门', '邮箱', '状态', '注册时间']
    ws.append(headers)

    status_map = {0: '禁用', 1: '启用', 2: '待审核'}
    for user in users:
        ws.append([
            user.id, user.username, user.role,
            user.department or '', user.email or '',
            status_map[user.status],
            user.created_at.strftime('%Y-%m-%d %H:%M:%S')
        ])

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f'{role}_list_{datetime.now().strftime("%Y%m%d")}.xlsx'
    return send_file(
        output, as_attachment=True, download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

# -----------------教师部分-----------------

@app.route('/teacher/dashboard')
def teacher_dashboard():
    if 'user_id' not in session or session.get('role') != 'teacher':
        return redirect(url_for('login'))
    courses = Course.query.filter_by(teacher_id=session['user_id']).all()
    return render_template('teacher/dashboard.html', courses=courses)

# ==========================================
# 4. 题型与题库管理模块
# ==========================================

# 删除题型 (先检查是否关联试卷，再删除)
@app.route('/types/delete/<int:type_id>', methods=['GET', 'POST'])
def delete_type(type_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # 1. 获取题型信息
    q_type = QuestionType.query.get_or_404(type_id)
    course_id = q_type.course_id

    # 2. 第一步：检查该题型下的题目是否关联到试卷
    # 先获取该题型下的所有题目ID
    question_ids = [q.id for q in Question.query.filter_by(type_id=type_id).all()]
    if question_ids:
        # 检查这些题目是否被试卷引用
        related_exams = ExamQuestion.query.filter(ExamQuestion.question_id.in_(question_ids)).first()
        if related_exams:
            flash(f"删除失败！该题型下有题目已被试卷引用，无法删除", "danger")
            return redirect(url_for('manage_types', course_id=course_id))

    # 3. 无关联则执行删除（先删题目，再删题型）
    Question.query.filter_by(type_id=type_id).delete(synchronize_session=False)
    db.session.delete(q_type)
    db.session.commit()

    flash(f"题型「{q_type.type_name}」及下属题目已成功删除！", "success")
    return redirect(url_for('manage_types', course_id=course_id))


# 删除单个题目 (先检查是否关联试卷，再删除)
@app.route('/question/delete/<int:q_id>', methods=['GET', 'POST'])
def delete_question(q_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # 1. 获取题目信息
    question = Question.query.get_or_404(q_id)
    type_id = question.type_id

    # 2. 检查该题目是否被试卷引用
    related_exams = ExamQuestion.query.filter_by(question_id=q_id).first()
    if related_exams:
        flash("删除失败！该题目已被试卷引用，无法删除", "danger")
        return redirect(url_for('list_questions', type_id=type_id))

    # 3. 无关联则执行删除
    db.session.delete(question)
    db.session.commit()

    flash("题目已成功删除！", "success")
    return redirect(url_for('list_questions', type_id=type_id))

# 课程下的题型列表页 (修复 BuildError 的关键)
@app.route('/course/<int:course_id>/types')
def manage_types(course_id):
    if 'user_id' not in session: return redirect(url_for('login'))
    course = Course.query.get_or_404(course_id)
    types = QuestionType.query.filter_by(course_id=course_id).all()
    return render_template('types.html', course=course, types=types)


# 新增题型
@app.route('/types/add', methods=['POST'])
def add_type():
    if 'user_id' not in session: return redirect(url_for('login'))
    course_id = request.form.get('course_id')
    name = request.form.get('type_name')
    new_type = QuestionType(course_id=course_id, type_name=name)
    db.session.add(new_type)
    db.session.commit()
    return redirect(url_for('manage_types', course_id=course_id))


# 题型下的题目列表
# 题型下的题目列表
@app.route('/type/<int:type_id>/questions')
def list_questions(type_id):
    if 'user_id' not in session: return redirect(url_for('login'))
    q_type = QuestionType.query.get_or_404(type_id)

    # 1. 获取所有筛选和搜索参数
    diff = request.args.get('difficulty')
    keyword = request.args.get('keyword', '').strip()
    search_type = request.args.get('search_type', 'content')  # 默认搜题干

    # 2. 基础查询
    query = Question.query.filter_by(type_id=type_id)

    # 3. 按难度筛选
    if diff:
        query = query.filter_by(difficulty=diff)

    # 4. 按关键词搜索 (模糊匹配)
    if keyword:
        if search_type == 'knowledge_point':
            # 搜索知识点列
            query = query.filter(Question.knowledge_point.contains(keyword))
        else:
            # 搜索题干内容列
            query = query.filter(Question.content.contains(keyword))

    questions = query.all()

    return render_template('questions.html',
                           q_type=q_type,
                           questions=questions)

# 题目添加与编辑
@app.route('/question/add/<int:type_id>', methods=['GET', 'POST'])
@app.route('/question/edit/<int:q_id>', methods=['GET', 'POST'])
def edit_question(type_id=None, q_id=None):
    if 'user_id' not in session: return redirect(url_for('login'))
    question = Question.query.get(q_id) if q_id else None
    target_type_id = question.type_id if question else type_id
    q_type = QuestionType.query.get(target_type_id)

    if request.method == 'POST':
        if not question:
            question = Question(type_id=target_type_id, course_id=q_type.course_id)
        question.content = request.form['content']
        question.options = request.form['options']
        question.answer = request.form['answer']
        question.analysis = request.form['analysis']
        question.difficulty = request.form['difficulty']
        question.knowledge_point = request.form['knowledge_point']
        db.session.add(question)
        db.session.commit()
        return redirect(url_for('list_questions', type_id=target_type_id))

    return render_template('edit_question.html', q_type=q_type, question=question)


# 题目批量操作
@app.route('/batch/<int:type_id>', methods=['GET', 'POST'])
def batch_ops(type_id):
    if 'user_id' not in session:
        # 未登录：返回JSON提示（AJAX接收）
        if request.method == 'POST':
            return {'success': False, 'msg': '请先登录！'}, 200
        return redirect(url_for('login'))

    # 获取该题型下的所有题目（供GET请求渲染勾选列表）
    questions = Question.query.filter_by(type_id=type_id).all()
    q_type = QuestionType.query.get_or_404(type_id)

    if request.method == 'POST':
        action = request.form.get('action')
        ids = request.form.getlist('q_ids')  # 获取选中的题目ID列表

        # 仅处理删除操作
        if action == 'delete':
            # 1. 校验是否选中题目（即时返回错误，不跳转）
            if not ids:
                return {
                    'success': False,
                    'msg': '请至少选择一道题目进行删除！'
                }, 200

            # 2. 核心逻辑：检查选中的题目是否关联试卷（即时校验）
            related_question_info = []
            for q_id in ids:
                related_exam_question = ExamQuestion.query.filter_by(question_id=q_id).first()
                if related_exam_question:
                    # 获取关联的试卷/课程/题目信息
                    exam = Exam.query.get(related_exam_question.exam_id)
                    course = Course.query.get(exam.course_id) if exam else None
                    exam_title = exam.title if exam else "未知试卷"
                    course_name = course.course_name if course else "未知课程"
                    question = Question.query.get(q_id)
                    q_content = question.content[:20] + "..." if question else "未知题目"
                    # 存储关联信息
                    related_question_info.append(
                        f"题目「{q_content}」（ID：{q_id}）已关联「{course_name}」课程的「{exam_title}」试卷")

            # 3. 存在关联：即时返回报错（不跳转）
            if related_question_info:
                error_msg = "批量删除失败！以下题目已被试卷引用，无法删除：<br>" + "<br>".join(related_question_info)
                return {
                    'success': False,
                    'msg': error_msg
                }, 200

            # 4. 无关联：执行批量删除（即时返回成功）
            try:
                Question.query.filter(Question.id.in_(ids)).delete(synchronize_session=False)
                db.session.commit()
                return {
                    'success': True,
                    'msg': f"成功删除 {len(ids)} 道题目！"
                }, 200
            except Exception as e:
                db.session.rollback()
                return {
                    'success': False,
                    'msg': f"批量删除失败：{str(e)}"
                }, 200

        # 非删除操作：返回错误
        return {
            'success': False,
            'msg': '仅支持批量删除操作！'
        }, 200

    # GET请求：渲染批量操作页面
    return render_template('batch.html', type_id=type_id, questions=questions)
# ==========================================
# 5. 考试管理模块 (含联动、多选、动态状态)
# ==========================================

# 考试列表页
@app.route('/exams')
def list_exams():
    if 'user_id' not in session: return redirect('/login')

    now = datetime.now()
    # 基础查询
    query = db.session.query(Exam, Course.course_name).join(Course, Exam.course_id == Course.id)
    query = query.filter(Course.teacher_id == session['user_id'])

    # --- 修复课程筛选逻辑 ---
    course_id = request.args.get('course_id')
    if course_id and course_id.strip(): # 确保不为空且不是空格
        query = query.filter(Exam.course_id == int(course_id))

    # --- 状态筛选逻辑 (保持你的时间逻辑) ---
    status_filter = request.args.get('status')
    if status_filter == '0':  # 未开始
        query = query.filter(Exam.start_time > now)
    elif status_filter == '1':  # 进行中
        query = query.filter(Exam.start_time <= now, Exam.end_time >= now)
    elif status_filter == '2':  # 已结束
        query = query.filter(Exam.end_time < now)

    # 排序并执行查询
    exams_raw = query.order_by(Exam.start_time.desc()).all()

    # 动态计算状态属性用于前端显示
    exams = []
    for e, cname in exams_raw:
        if now < e.start_time:
            e.status = 0
        elif e.start_time <= now <= e.end_time:
            e.status = 1
        else:
            e.status = 2
        exams.append((e, cname))

    courses = Course.query.filter_by(teacher_id=session['user_id']).all()
    return render_template('exams/list.html', exams=exams, courses=courses)

# 课程联动 API：根据课程 ID 获取题目
@app.route('/api/questions_by_course/<int:course_id>')
def api_get_questions(course_id):
    if 'user_id' not in session: return {"data": []}
    questions = Question.query.filter_by(course_id=course_id).all()
    return {"data": [{
        "id": q.id,
        "content": q.content[:50],
        "kp": q.knowledge_point,
        "diff": q.difficulty
    } for q in questions]}


# 考试管理模块 - 删除考试（级联删除所有关联数据）
@app.route('/exams/delete/<int:exam_id>', methods=['GET', 'POST'])
def delete_exam(exam_id):
    if 'user_id' not in session or session.get('role') != 'teacher':
        flash("无权限执行此操作！", "danger")
        return redirect(url_for('list_exams'))

    # 1. 获取考试信息（验证考试存在且属于当前老师）
    exam = Exam.query.get_or_404(exam_id)
    course = Course.query.get(exam.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        flash("无权限删除该考试！", "danger")
        return redirect(url_for('list_exams'))

    try:
        # 2. 级联删除所有关联数据（按依赖顺序删除）
        # 2.1 删除答题明细（exam_answers）
        ExamAnswer.query.filter_by(exam_id=exam_id).delete(synchronize_session=False)
        # 2.2 删除考试提交记录（exam_submissions）
        ExamSubmission.query.filter_by(exam_id=exam_id).delete(synchronize_session=False)
        # 2.3 删除考试-题目关联（exam_questions）
        ExamQuestion.query.filter_by(exam_id=exam_id).delete(synchronize_session=False)
        # 2.4 删除考试-班级关联（exam_classes）
        ExamClass.query.filter_by(exam_id=exam_id).delete(synchronize_session=False)
        # 2.5 最后删除考试本身
        db.session.delete(exam)

        db.session.commit()
        flash(f"考试「{exam.title}」及所有关联数据已成功删除！", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"删除失败：{str(e)}", "danger")

    return redirect(url_for('list_exams'))

# 根据课程 ID 获取授课班级 API
@app.route('/api/classes_by_course/<int:course_id>')
def api_get_classes(course_id):
    if 'user_id' not in session: return {"data": []}
    # 联表查询：从 classes 表中找出在 class_courses 表里关联了该课程的班级
    classes = db.session.query(Class).join(ClassCourse, Class.id == ClassCourse.class_id) \
        .filter(ClassCourse.course_id == course_id).all()

    return {"data": [{
        "id": c.id,
        "name": c.class_name,
        "major": c.major
    } for c in classes]}
# 创建与编辑考试 (二合一)
# 创建与编辑考试 (修复了分值无法保存和回显的问题)
# 修改后的编辑考试逻辑
@app.route('/exams/edit', methods=['GET', 'POST'])
@app.route('/exams/edit/<int:exam_id>', methods=['GET', 'POST'])
def edit_exam(exam_id=None):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    exam = Exam.query.get(exam_id) if exam_id else None

    if request.method == 'POST':
        title = request.form.get('title')
        course_id = request.form.get('course_id')
        duration = request.form.get('duration')
        st_str = request.form['start_time'].replace('T', ' ')
        et_str = request.form['end_time'].replace('T', ' ')

        if st_str >= et_str:
            flash("保存失败：结束时间必须晚于开始时间！")
            return redirect(request.url)

        # ---------------------------------------------------------
        # 【核心修改点】：如果是编辑已有考试，先清空所有关联数据
        # ---------------------------------------------------------
        if exam:
            # 1. 删除所有学生的答题明细
            ExamAnswer.query.filter_by(exam_id=exam.id).delete()
            # 2. 删除所有学生的提交记录（成绩）
            ExamSubmission.query.filter_by(exam_id=exam.id).delete()
            # 3. 删除旧的题目关联 (原本已有)
            ExamQuestion.query.filter_by(exam_id=exam.id).delete()
            # 4. 删除旧的班级关联 (原本已有)
            ExamClass.query.filter_by(exam_id=exam.id).delete()
            # 注意：此处不需要 commit，后面统一提交即可
        else:
            exam = Exam()
            db.session.add(exam)

        # 更新考试基本信息
        exam.title = title
        exam.course_id = course_id
        exam.duration = duration
        exam.start_time = st_str
        exam.end_time = et_str

        db.session.flush()  # 确保获取 ID

        # ---------------------------------------------------------
        # 重新插入新的关联数据
        # ---------------------------------------------------------

        # 重新保存班级关联
        selected_class_ids = request.form.getlist('class_ids')
        for cid in selected_class_ids:
            db.session.add(ExamClass(exam_id=exam.id, class_id=cid))

        # 重新保存题目及分值
        selected_q_ids = request.form.getlist('q_ids')
        for qid in selected_q_ids:
            raw_score = request.form.get(f'score_{qid}', 10)
            try:
                score_val = int(raw_score)
            except ValueError:
                score_val = 10

            db.session.add(ExamQuestion(
                exam_id=exam.id,
                question_id=qid,
                score=score_val
            ))

        db.session.commit()
        flash("考试已重新发布，旧的考试成绩和答卷已清空。")
        return redirect(url_for('list_exams'))

    # --- GET 请求：初始化页面数据 ---

    courses = Course.query.filter_by(teacher_id=session['user_id']).all()

    # 初始化的变量
    all_classes = []
    selected_classes = []
    selected_questions = []
    initial_questions = []
    scores_dict = {}  # 用于存储 {题目ID: 分值} 的字典，供前端回显

    if exam:
        # 1. 加载当前课程下的所有班级
        all_classes = db.session.query(Class).join(ClassCourse, Class.id == ClassCourse.class_id) \
            .filter(ClassCourse.course_id == exam.course_id).all()

        # 2. 获取该考试已勾选的班级 ID 列表
        selected_classes = [ec.class_id for ec in ExamClass.query.filter_by(exam_id=exam.id).all()]

        # 3. 获取该考试已勾选的题目 ID 列表
        eq_records = ExamQuestion.query.filter_by(exam_id=exam.id).all()
        selected_questions = [eq.question_id for eq in eq_records]

        # 4. 构造分值字典 (回显核心)
        # 结果类似于 {101: 5, 102: 20}
        for eq in eq_records:
            scores_dict[eq.question_id] = eq.score

        # 5. 加载题目池 (当前课程下的所有题目)
        initial_questions = Question.query.filter_by(course_id=exam.course_id).all()

    return render_template(
        'exams/edit_exam.html',
        exam=exam,
        courses=courses,
        classes=all_classes,
        selected_classes=selected_classes,
        initial_questions=initial_questions,
        selected_questions=selected_questions,
        scores_dict=scores_dict  # 传给前端模板
    )
# 考试分析页
@app.route('/exams/analysis/<int:exam_id>')
def exam_analysis(exam_id):
    if 'user_id' not in session: return redirect(url_for('login'))
    exam = Exam.query.get_or_404(exam_id)

    # --- 1. 获取该考试关联的所有班级 (供筛选器使用) ---
    exam_classes = db.session.query(Class).join(ExamClass, Class.id == ExamClass.class_id) \
        .filter(ExamClass.exam_id == exam_id).all()

    # --- 2. 获取筛选参数 ---
    selected_class_id = request.args.get('class_id', type=int)

    # --- 3. 核心逻辑：确定要统计的学生 ID 范围 ---
    # 如果选了班级，只看该班级的学生；没选则看所有参加考试的学生
    student_id_query = db.session.query(ClassStudent.student_id)
    if selected_class_id:
        student_id_query = student_id_query.filter(ClassStudent.class_id == selected_class_id)
    else:
        # 如果没选班级，范围是该考试关联的所有班级的学生
        related_class_ids = [c.id for c in exam_classes]
        student_id_query = student_id_query.filter(ClassStudent.class_id.in_(related_class_ids))

    target_student_ids = [s[0] for s in student_id_query.all()]

    # --- 4. 整体统计 (基于筛选后的学生) ---
    res_full = db.session.query(func.sum(ExamQuestion.score)).filter(ExamQuestion.exam_id == exam_id).scalar()
    full_score = float(res_full) if res_full else 0.0

    # 筛选后的提交记录
    submission_query = db.session.query(ExamSubmission, User.username) \
        .outerjoin(User, ExamSubmission.student_id == User.id) \
        .filter(ExamSubmission.exam_id == exam_id) \
        .filter(ExamSubmission.student_id.in_(target_student_ids))

    details = submission_query.order_by(ExamSubmission.total_score.desc()).all()

    if not details or full_score == 0:
        empty_stats = {
            'full_score': full_score, 'avg_score': 0, 'max_score': 0, 'min_score': 0,
            'pass_rate': 0, 'total_students': 0, 'dist': [0, 0, 0, 0, 0]
        }
        return render_template('exams/analysis.html', exam=exam, stats=empty_stats,
                               details=[], question_stats=[], exam_classes=exam_classes,
                               selected_class_id=selected_class_id)

    scores = [sub.total_score for sub, uname in details]
    total_students = len(scores)
    stats = {
        'full_score': full_score,
        'avg_score': round(sum(scores) / total_students, 1),
        'max_score': max(scores),
        'min_score': min(scores),
        'pass_rate': round((len([s for s in scores if s >= full_score * 0.6]) / total_students) * 100, 1),
        'total_students': total_students,
        'dist': [
            len([s for s in scores if s < full_score * 0.6]),
            len([s for s in scores if full_score * 0.6 <= s < full_score * 0.7]),
            len([s for s in scores if full_score * 0.7 <= s < full_score * 0.8]),
            len([s for s in scores if full_score * 0.8 <= s < full_score * 0.9]),
            len([s for s in scores if s >= full_score * 0.9])
        ]
    }

    # --- 5. 单题深度分析 (也需要基于筛选后的学生) ---
    questions_in_exam = db.session.query(Question, ExamQuestion.score, QuestionType.type_name) \
        .join(ExamQuestion, Question.id == ExamQuestion.question_id) \
        .join(QuestionType, Question.type_id == QuestionType.id) \
        .filter(ExamQuestion.exam_id == exam_id).all()

    # 只获取目标学生的答题记录
    all_answers = ExamAnswer.query.filter(
        ExamAnswer.exam_id == exam_id,
        ExamAnswer.student_id.in_(target_student_ids)
    ).all()

    question_stats = []
    for q, q_score, q_type in questions_in_exam:
        q_ans_list = [a for a in all_answers if a.question_id == q.id]
        count = len(q_ans_list)
        correct_count = len([a for a in q_ans_list if a.is_correct == 1])
        correct_rate = round((correct_count / count * 100), 1) if count > 0 else 0

        stat_item = {
            'id': q.id, 'content': q.content, 'type': q_type, 'answer': q.answer,
            'correct_rate': correct_rate, 'count': count,
            'options_analysis': [], 'top_answers': []
        }

        if q_type in ['单选题', '判断题', '多选题']:
            option_counts = {}
            for a in q_ans_list:
                if not a.student_answer: continue
                sub_ans = a.student_answer.split(',') if q_type == '多选题' else [a.student_answer]
                for s in sub_ans:
                    s = s.strip().upper()
                    option_counts[s] = option_counts.get(s, 0) + 1
            for opt, opt_count in option_counts.items():
                percent = round((opt_count / count * 100), 1) if count > 0 else 0
                stat_item['options_analysis'].append({'option': opt, 'percent': percent, 'count': opt_count})
            stat_item['options_analysis'].sort(key=lambda x: x['option'])
        else:
            text_counts = {}
            for a in q_ans_list:
                val = a.student_answer.strip() if a.student_answer else "（未作答）"
                text_counts[val] = text_counts.get(val, 0) + 1
            sorted_texts = sorted(text_counts.items(), key=lambda x: x[1], reverse=True)[:4]
            for text, t_count in sorted_texts:
                stat_item['top_answers'].append({
                    'text': text, 'count': t_count, 'percent': round((t_count / count * 100), 1) if count > 0 else 0
                })
        question_stats.append(stat_item)

    return render_template('exams/analysis.html', exam=exam, stats=stats, details=details,
                           question_stats=question_stats, exam_classes=exam_classes,
                           selected_class_id=selected_class_id)

# 老师查看特定学生的作答详情
@app.route('/exams/analysis/student/<int:exam_id>/<int:student_id>')
def view_student_paper(exam_id, student_id):
    if 'user_id' not in session or session.get('role') != 'teacher':
        return redirect(url_for('login'))

    exam = Exam.query.get_or_404(exam_id)
    student = User.query.get_or_404(student_id)

    # 1. 获取该学生的提交主记录
    sub = ExamSubmission.query.filter_by(exam_id=exam_id, student_id=student_id).first_or_404()

    # 2. 计算考试总分 (用于得分率)
    full_score_res = db.session.query(func.sum(ExamQuestion.score)).filter(ExamQuestion.exam_id == exam_id).scalar()
    full_score = float(full_score_res) if full_score_res else 0.0

    # 3. 获取详细作答结果 (模仿学生端的查询逻辑)
    results = db.session.query(Question, ExamAnswer, ExamQuestion.score, QuestionType.type_name) \
        .join(ExamAnswer, Question.id == ExamAnswer.question_id) \
        .join(ExamQuestion, Question.id == ExamQuestion.question_id) \
        .join(QuestionType, Question.type_id == QuestionType.id) \
        .filter(
        ExamAnswer.student_id == student_id,
        ExamAnswer.exam_id == exam_id,
        ExamQuestion.exam_id == exam_id
    ).all()

    accuracy = int((sub.total_score / full_score) * 100) if full_score > 0 else 0
    c_count = len([r for r in results if r[1].is_correct == 1])
    w_count = len(results) - c_count

    return render_template('exams/student_paper_view.html',
                           exam=exam,
                           student=student,
                           sub=sub,
                           results=results,
                           accuracy=accuracy,
                           c_count=c_count,
                           w_count=w_count)

# ---------------- 学生相关 ----------------

@app.route('/student/exams')
def student_exam_list():
    # 1. 权限校验：仅学生可访问
    if 'user_id' not in session or session.get('role') != 'student':
        return redirect(url_for('login'))

    now = datetime.now()
    student_id = session['user_id']

    # 2. 正确查询该学生所属的所有课程（用于筛选栏）
    # 路径：Course ← ClassCourse ← ClassStudent → User(student)
    student_courses = db.session.query(Course).join(
        ClassCourse, Course.id == ClassCourse.course_id
    ).join(
        ClassStudent, ClassCourse.class_id == ClassStudent.class_id
    ).filter(
        ClassStudent.student_id == student_id
    ).distinct().all()

    # 3. 基础查询：该学生的所有考试
    # 路径：Exam ← Course, Exam ← ExamClass ← ClassStudent → User(student)
    query = db.session.query(Exam, Course.course_name).join(
        Course, Exam.course_id == Course.id
    ).join(
        ExamClass, Exam.id == ExamClass.exam_id
    ).join(
        ClassStudent, ExamClass.class_id == ClassStudent.class_id
    ).filter(
        ClassStudent.student_id == student_id
    )

    # 4. 处理筛选条件：先处理【课程筛选】（查询层筛选，减少数据量）
    course_id = request.args.get('course_id')
    if course_id and course_id.isdigit() and int(course_id) > 0:
        # 确保 course_id 是有效数字且大于0
        query = query.filter(Exam.course_id == int(course_id))

    # 5. 执行查询：获取【课程筛选后】的原始数据
    # 关键修复：这里必须使用添加了课程筛选条件的 query
    exams_raw = query.all()

    # 6. 处理【状态筛选】和【待参加计数】（内存层筛选，因为 status_code 是动态计算的）
    status = request.args.get('status')
    exams = []
    pending_exam_count = 0  # 待参加考试计数

    for e, cname in exams_raw:
        # 计算考试状态码（0=未开始，1=进行中，2=已结束）
        if now < e.start_time:
            e.status_code = 0
        elif e.start_time <= now <= e.end_time:
            e.status_code = 1
        else:
            e.status_code = 2

        # 检查是否已提交答卷
        sub = ExamSubmission.query.filter_by(exam_id=e.id, student_id=student_id).first()
        e.has_submitted = True if sub else False
        e.score = sub.total_score if sub else None

        # 统计待参加考试：未开始（0） 或 进行中但未提交（1且未提交）
        if (e.status_code == 0) or (e.status_code == 1 and not e.has_submitted):
            pending_exam_count += 1

        # 应用状态筛选：
        # - 无状态筛选：全部保留
        # - 有状态筛选：仅保留状态匹配的考试
        if status is None or status == "":
            exams.append((e, cname))
        else:
            try:
                # 安全转换为整数，避免非数字的 status 参数
                status_int = int(status)
                if status_int == e.status_code:
                    exams.append((e, cname))
            except ValueError:
                # 如果 status 不是有效数字，视为无筛选
                exams.append((e, cname))

    # 7. 渲染模板
    return render_template(
        'student/exam_list.html',
        exams=exams,
        student_courses=student_courses,
        pending_exam_count=pending_exam_count
    )

@app.route('/student/exam/run/<int:exam_id>')
def exam_run(exam_id):
    if 'user_id' not in session: return redirect('/login')
    now = datetime.now()
    exam = Exam.query.get_or_404(exam_id)
    if now < exam.start_time or now > exam.end_time: return redirect(url_for('student_exam_list'))
    if ExamSubmission.query.filter_by(exam_id=exam_id, student_id=session['user_id']).first():
        return redirect(url_for('exam_result', exam_id=exam_id))

    questions = db.session.query(Question.id, Question.content, Question.options, QuestionType.type_name) \
        .join(QuestionType, Question.type_id == QuestionType.id) \
        .join(ExamQuestion, Question.id == ExamQuestion.question_id) \
        .filter(ExamQuestion.exam_id == exam_id).all()
    return render_template('student/exam_run.html', exam=exam, questions=questions, now=now)


@app.route('/student/exam/submit/<int:exam_id>', methods=['POST'])
def exam_submit(exam_id):
    if 'user_id' not in session: return redirect(url_for('login'))
    student_id = session['user_id']

    # 1. 创建或获取提交主记录 (exam_submissions)
    submission = ExamSubmission.query.filter_by(exam_id=exam_id, student_id=student_id).first()
    if not submission:
        submission = ExamSubmission(exam_id=exam_id, student_id=student_id, total_score=0, submit_time=datetime.now())
        db.session.add(submission)
    else:
        submission.submit_time = datetime.now()  # 如果是重新提交，更新时间

    db.session.flush()

    # 2. 获取题目列表进行判定
    questions = db.session.query(Question, ExamQuestion.score, QuestionType.type_name) \
        .join(ExamQuestion, Question.id == ExamQuestion.question_id) \
        .join(QuestionType, Question.type_id == QuestionType.id) \
        .filter(ExamQuestion.exam_id == exam_id).all()

    total_score = 0
    for q, q_score, q_type in questions:
        # 处理不同题型的答案获取
        if q_type == '多选题':
            ans_list = request.form.getlist(f'q_{q.id}')
            ans_list.sort()
            student_ans = ",".join(ans_list)
        else:
            student_ans = request.form.get(f'q_{q.id}', '').strip()

        is_correct = 1 if student_ans.upper() == q.answer.upper() else 0
        if is_correct: total_score += q_score

        # 3. 【核心修改】：匹配 学生+考试+题目
        ans_record = ExamAnswer.query.filter_by(
            student_id=student_id,
            exam_id=exam_id,
            question_id=q.id
        ).first()

        if ans_record:
            # 如果存在则覆盖
            ans_record.student_answer = student_ans
            ans_record.is_correct = is_correct
            ans_record.submission_id = submission.id  # 更新最新的提交关联ID
        else:
            # 如果不存在则新建
            ans_record = ExamAnswer(
                exam_id=exam_id,
                student_id=student_id,
                submission_id=submission.id,
                question_id=q.id,
                student_answer=student_ans,
                is_correct=is_correct
            )
            db.session.add(ans_record)

    submission.total_score = total_score
    db.session.commit()
    return redirect(url_for('exam_result', exam_id=exam_id))

@app.route('/student/exam/result/<int:exam_id>')
def exam_result(exam_id):
    if 'user_id' not in session: return redirect('/login')
    student_id = session['user_id']

    # 1. 获取该学生该场考试的提交主记录
    sub = ExamSubmission.query.filter_by(exam_id=exam_id, student_id=student_id).first_or_404()

    # 2. 计算考试总分 (用于得分率)
    full_score_res = db.session.query(func.sum(ExamQuestion.score)) \
        .filter(ExamQuestion.exam_id == exam_id).scalar()
    full_score = float(full_score_res) if full_score_res else 0.0

    # 3. 【核心修改】：多重匹配查询答题明细
    # 增加 ExamAnswer.student_id == student_id 的过滤条件
    results = db.session.query(Question, ExamAnswer, ExamQuestion.score, QuestionType.type_name) \
        .join(ExamAnswer, Question.id == ExamAnswer.question_id) \
        .join(ExamQuestion, Question.id == ExamQuestion.question_id) \
        .join(QuestionType, Question.type_id == QuestionType.id) \
        .filter(
            ExamAnswer.student_id == student_id,    # 匹配学生ID
            ExamAnswer.exam_id == exam_id,          # 匹配考试ID
            ExamQuestion.exam_id == exam_id         # 确保是该场考试的分值
        ).all()

    accuracy = int((sub.total_score / full_score) * 100) if full_score > 0 else 0
    c_count = len([r for r in results if r[1].is_correct == 1])
    w_count = len(results) - c_count

    return render_template('student/exam_result.html',
                           sub=sub,
                           results=results,
                           accuracy=accuracy,
                           c_count=c_count,
                           w_count=w_count)



import openpyxl
import json
import pandas as pd
import io
import re  # 必须导入正则表达式库
from flask import send_file, Response


# ==========================================
# 6. 批量上传模块
# ==========================================

def format_val(val):
    """清理数据：处理 float 问题，转为字符串"""
    if pd.isna(val): return ""
    if isinstance(val, (float, int)):
        # 如果是 1.0 这种没有小数部分的，转为 int 再转 str，避免出现 .0
        if isinstance(val, float) and val.is_integer():
            return str(int(val))
        return str(val)
    return str(val).strip()


def parse_multiline_options_to_text(options_raw):
    """
    将 Excel 换行内容解析并格式化为纯文本：
    A. 内容
    B. 内容
    """
    if pd.isna(options_raw) or str(options_raw).strip() == "":
        return ""

    # 统一换行符并拆分
    lines = str(options_raw).replace('\r\n', '\n').split('\n')

    formatted_lines = []
    alphabet = ['A', 'B', 'C', 'D', 'E', 'F', 'G']
    auto_idx = 0

    for line in lines:
        line = line.strip()
        if not line: continue

        # 匹配是否已经自带了 A. B. 等前缀
        match = re.match(r'^([A-G]|[a-g])[\.\:：．\s\)\)i\-]*\s*(.*)$', line)

        if match:
            key = match.group(1).upper()
            content = match.group(2).strip()
            # 格式化为标准格式 "A. 内容"
            formatted_lines.append(f"{key}. {content}")
        else:
            # 如果没写前缀，自动按照顺序分配 A, B, C...
            if auto_idx < len(alphabet):
                key = alphabet[auto_idx]
                formatted_lines.append(f"{key}. {line}")
                auto_idx += 1

    return "\n".join(formatted_lines)


# --- 下载模板函数 ---
@app.route('/question/template/download')
def download_template():
    columns = [
        "题干内容(必填)", "题型ID(必填)", "难度(1-3)",
        "选项列表(仅限选择题，每行一个选项，如A.内容)",
        "正确答案(必填)", "解析", "知识点"
    ]
    # 添加一个示例行
    example = {
        "题干内容(必填)": "示例：1+1等于几？",
        "题型ID(必填)": 1,
        "难度(1-3)": 1,
        "选项列表(仅限选择题，每行一个选项，如A.内容)": "A. 1\nB. 2\nC. 3\nD. 4",
        "正确答案(必填)": "B",
        "解析": "基础数学加法",
        "知识点": "数学"
    }
    df = pd.DataFrame([example], columns=columns)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='模板说明')
    output.seek(0)

    return send_file(output, as_attachment=True, download_name="题目导入模板.xlsx")


# --- 导入函数 (修复了变量未定义的问题) ---
@app.route('/question/import/<int:course_id>', methods=['POST'])
def import_questions(course_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    file = request.files.get('file')
    if not file:
        flash("请选择文件", "danger")
        return redirect(url_for('manage_types', course_id=course_id))

    try:
        df = pd.read_excel(file)

        # 【关键修复】：定义列名映射变量
        # 自动寻找包含关键字的列名，防止 Excel 标题微小差异导致读取失败
        content_col = next((c for c in df.columns if "题干内容" in str(c)), None)
        type_col = next((c for c in df.columns if "题型ID" in str(c)), None)
        diff_col = next((c for c in df.columns if "难度" in str(c)), None)
        opt_col = next((c for c in df.columns if "选项列表" in str(c)), None)
        ans_col = next((c for c in df.columns if "正确答案" in str(c)), None)
        analysis_col = next((c for c in df.columns if "解析" in str(c)), None)
        kp_col = next((c for c in df.columns if "知识点" in str(c)), None)

        import_count = 0
        error_rows = []

        for index, row in df.iterrows():
            try:
                # 1. 获取题干内容（必须有内容才处理）
                content = format_val(row.get(content_col))
                if not content:
                    continue

                # 2. 处理选项文本
                options_raw = row.get(opt_col)
                options_text = parse_multiline_options_to_text(options_raw)

                # 3. 准备其他字段并存入数据库
                new_q = Question(
                    course_id=course_id,
                    type_id=int(float(row.get(type_col, 0))) if pd.notna(row.get(type_col)) else 0,
                    content=content,
                    options=options_text,  # 存为纯文本字符串
                    answer=format_val(row.get(ans_col)),
                    analysis=format_val(row.get(analysis_col)),
                    difficulty=int(float(row.get(diff_col, 1))) if pd.notna(row.get(diff_col)) else 1,
                    knowledge_point=format_val(row.get(kp_col))
                )
                db.session.add(new_q)
                import_count += 1

            except Exception as row_err:
                error_rows.append(f"第 {index + 2} 行处理出错: {str(row_err)}")

        db.session.commit()

        if import_count > 0:
            flash(f"成功导入 {import_count} 道题目！", "success")
        if error_rows:
            flash(f"部分导入失败：{'; '.join(error_rows)}", "warning")

    except Exception as e:
        db.session.rollback()
        flash(f"导入过程中发生系统错误: {str(e)}", "danger")

    return redirect(url_for('manage_types', course_id=course_id))



#-----课程----------#
#以下是课程管理部分---------------------------------------------------------------------------------------

# 创建上传文件夹
UPLOAD_FOLDER = 'static/uploads'
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)


# 富文本编辑器图片上传路由（兼容 Summernote）
@app.route('/upload', methods=['POST'])
def upload_file():
    if 'user_id' not in session:
        return {'error': '未登录'}, 401

    # 支持两种方式上传：'file' 和 'upload'
    if 'file' not in request.files and 'upload' not in request.files:
        return {'error': '没有文件'}, 400

    # 获取文件
    if 'file' in request.files:
        file = request.files['file']
    else:
        file = request.files['upload']

    if file.filename == '':
        return {'error': '没有选择文件'}, 400

    # 检查文件扩展名
    allowed_extensions = {'png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'}
    ext = file.filename.rsplit('.', 1)[1].lower() if '.' in file.filename else ''

    if ext not in allowed_extensions:
        return {'error': '只允许上传图片文件'}, 400

    # 生成唯一文件名
    timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
    filename = secure_filename(file.filename)
    unique_filename = f"{timestamp}_{filename}"

    # 保存文件
    filepath = os.path.join(UPLOAD_FOLDER, unique_filename)
    file.save(filepath)

    # 返回文件URL（兼容 Summernote）
    file_url = f"/static/uploads/{unique_filename}"

    return {
        'location': file_url  # Summernote 需要 location 字段
    }


# 确保静态文件可访问
@app.route('/static/uploads/<filename>')
def serve_upload(filename):
    return send_from_directory(UPLOAD_FOLDER, filename)




# ==========================================
# 课程管理模块
# ==========================================

@app.route('/courses')
def list_courses():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # 获取查询参数
    search = request.args.get('search', '')
    status = request.args.get('status', '')
    sort_by = request.args.get('sort', 'status')

    # 基础查询：只显示当前教师的课程
    query = Course.query.filter_by(teacher_id=session['user_id'])

    # 搜索条件
    if search:
        query = query.filter(Course.course_name.like(f'%{search}%'))

    # 状态筛选
    if status != '':
        query = query.filter_by(status=int(status))

    # 排序
    if sort_by == 'name':
        query = query.order_by(Course.course_name)
    else:  # 默认按状态排序
        query = query.order_by(Course.status)

    courses = query.all()
    return render_template('courses/list.html', courses=courses)


@app.route('/courses/create', methods=['GET', 'POST'])
def create_course():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # 获取所有班级
    all_classes = Class.query.all()

    if request.method == 'POST':
        # 创建新课程
        new_course = Course(
            course_name=request.form['course_name'],
            teacher_id=session['user_id'],
            credits=float(request.form.get('credits', 0)),
            description=request.form.get('description', ''),
            syllabus=request.form.get('syllabus', ''),
            status=int(request.form.get('status', 0))
        )
        db.session.add(new_course)
        db.session.flush()  # 获取课程ID

        # 处理关联班级
        class_ids = request.form.getlist('class_ids')
        for class_id in class_ids:
            if class_id:
                cc = ClassCourse(class_id=class_id, course_id=new_course.id)
                db.session.add(cc)

        db.session.commit()
        flash('课程创建成功！', 'success')
        return redirect(url_for('list_courses'))

    return render_template('courses/create.html', all_classes=all_classes)


@app.route('/courses/edit/<int:course_id>', methods=['GET', 'POST'])
def edit_course(course_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    course = Course.query.get_or_404(course_id)

    # 验证课程归属
    if int(course.teacher_id) != int(session['user_id']):
        flash('无权编辑此课程', 'error')
        return redirect(url_for('list_courses'))

    # 获取所有班级
    all_classes = Class.query.all()

    # 获取已关联的班级ID
    selected_classes = [cc.class_id for cc in ClassCourse.query.filter_by(course_id=course_id).all()]

    if request.method == 'POST':
        # 更新课程信息
        course.course_name = request.form['course_name']
        course.credits = float(request.form.get('credits', 0))
        course.description = request.form.get('description', '')
        course.syllabus = request.form.get('syllabus', '')
        course.status = int(request.form.get('status', 0))

        # 处理关联班级（先删除旧的，再添加新的）
        ClassCourse.query.filter_by(course_id=course_id).delete()

        class_ids = request.form.getlist('class_ids')
        for class_id in class_ids:
            if class_id:
                cc = ClassCourse(class_id=class_id, course_id=course_id)
                db.session.add(cc)

        db.session.commit()
        flash('课程更新成功！', 'success')
        return redirect(url_for('list_courses'))

    return render_template('courses/edit.html', course=course, all_classes=all_classes,
                           selected_classes=selected_classes)


@app.route('/courses/delete/<int:course_id>')
def delete_course(course_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    course = Course.query.get_or_404(course_id)

    # 验证课程归属
    if int(course.teacher_id) != int(session['user_id']):
        flash('无权删除此课程', 'error')
        return redirect(url_for('list_courses'))

    db.session.delete(course)
    db.session.commit()
    flash('课程删除成功！', 'success')
    return redirect(url_for('list_courses'))


@app.route('/courses/batch', methods=['POST'])
def batch_courses():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    course_ids = request.form.getlist('course_ids')
    action = request.form.get('batch_action')

    if not course_ids:
        flash('请选择要操作的课程', 'warning')
        return redirect(url_for('list_courses'))

    # 获取当前教师的所有课程ID
    teacher_courses = Course.query.filter_by(teacher_id=session['user_id']) \
        .with_entities(Course.id).all()
    teacher_course_ids = [c.id for c in teacher_courses]

    # 过滤出属于当前教师的课程ID
    valid_course_ids = [int(cid) for cid in course_ids if int(cid) in teacher_course_ids]

    if action == 'delete':
        for course_id in valid_course_ids:
            course = Course.query.get(course_id)
            if course:
                # 删除相关记录
                ClassCourse.query.filter_by(course_id=course_id).delete()
                QuestionType.query.filter_by(course_id=course_id).delete()
                Question.query.filter_by(course_id=course_id).delete()
                # 删除课程
                db.session.delete(course)
        db.session.commit()
        flash(f'成功删除 {len(valid_course_ids)} 门课程', 'success')

    elif action and action.startswith('status_'):
        new_status = int(action.split('_')[1])
        Course.query.filter(Course.id.in_(valid_course_ids)).update(
            {'status': new_status},
            synchronize_session=False
        )
        db.session.commit()
        flash(f'成功更新 {len(valid_course_ids)} 门课程状态', 'success')

    return redirect(url_for('list_courses'))


@app.route('/courses/status/<int:course_id>', methods=['POST'])
def update_course_status(course_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    course = Course.query.get_or_404(course_id)

    if int(course.teacher_id) != int(session['user_id']):
        flash('无权修改此课程', 'error')
        return redirect(url_for('list_courses'))

    new_status = request.form.get('status')
    if new_status is not None:
        course.status = int(new_status)
        db.session.commit()
        flash('课程状态更新成功！', 'success')

    return redirect(url_for('course_detail', course_id=course_id))


@app.route('/courses/<int:course_id>')
def course_detail(course_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    course = Course.query.get_or_404(course_id)

    # 验证课程归属
    if int(course.teacher_id) != int(session['user_id']):
        flash('无权查看此课程', 'error')
        return redirect(url_for('list_courses'))

    # 获取关联班级
    classes = db.session.query(Class). \
        join(ClassCourse, Class.id == ClassCourse.class_id). \
        filter(ClassCourse.course_id == course_id).all()

    # 获取教师信息
    teacher = User.query.get(course.teacher_id)

    # 统计题型和题目数量
    type_count = QuestionType.query.filter_by(course_id=course_id).count()
    question_count = Question.query.filter_by(course_id=course_id).count()
    exam_count = Exam.query.filter_by(course_id=course_id).count()

    return render_template('courses/detail.html',
                           course=course,
                           classes=classes,
                           teacher=teacher,
                           type_count=type_count,
                           question_count=question_count,
                           exam_count=exam_count)



@app.route('/student/courses')
@login_required
def student_courses():
    # 获取当前登录的学生
    student_id = session['user_id']

    # 验证学生身份
    student = User.query.get(student_id)
    if not student or student.role != 'student':
        flash('权限错误', 'danger')
        return redirect(url_for('dashboard'))

    # 获取搜索和筛选参数
    search = request.args.get('search', '')
    status_filter = request.args.get('status', '')

    # 修改查询逻辑：通过 ClassStudent 表获取学生所在的班级
    student_class_ids = [cs.class_id for cs in ClassStudent.query.filter_by(student_id=student_id).all()]

    # 获取这些班级关联的课程ID
    if student_class_ids:
        # 查询 ClassCourse 获取课程ID
        course_ids = db.session.query(ClassCourse.course_id).filter(
            ClassCourse.class_id.in_(student_class_ids)
        ).distinct().all()
        course_ids = [cid[0] for cid in course_ids]

        # 查询课程
        query = Course.query.filter(Course.id.in_(course_ids))
    else:
        # 学生没有加入任何班级
        query = Course.query.filter(Course.id == -1)  # 空查询

    # 应用搜索条件
    if search:
        query = query.filter(
            or_(
                Course.course_name.ilike(f'%{search}%'),
                Course.description.ilike(f'%{search}%')
            )
        )

    # 应用状态筛选
    if status_filter and status_filter != 'all':
        query = query.filter(Course.status == int(status_filter))
    else:
        # 默认显示未开始、进行中、已结束的课程，不显示下架的
        query = query.filter(Course.status != 3)

    # 排序
    query = query.order_by(Course.status.asc(), Course.course_name.asc())

    # 获取课程列表
    courses = query.all()

    # 为每个课程获取教师信息和班级信息
    for course in courses:
        # 获取教师信息
        if not hasattr(course, 'teacher'):
            course.teacher = User.query.get(course.teacher_id)

        # 获取课程关联的班级
        course_class_ids = [cc.class_id for cc in ClassCourse.query.filter_by(course_id=course.id).all()]
        course.classes_list = Class.query.filter(Class.id.in_(course_class_ids)).all() if course_class_ids else []

    return render_template('courses/student_courses.html',
                           courses=courses,
                           search=search,
                           status_filter=status_filter)


@app.route('/student/course/<int:course_id>')
@login_required
def student_course_detail(course_id):
    # 获取当前登录的学生
    student_id = session['user_id']
    student = User.query.get(student_id)

    if not student or student.role != 'student':
        flash('权限错误', 'danger')
        return redirect(url_for('dashboard'))

    # 获取课程详情
    course = Course.query.get_or_404(course_id)

    # 检查学生是否有权限查看此课程
    # 通过 ClassStudent 和 ClassCourse 验证
    has_access = db.session.query(
        ClassCourse
    ).join(
        ClassStudent,
        and_(
            ClassCourse.class_id == ClassStudent.class_id,
            ClassStudent.student_id == student_id
        )
    ).filter(
        ClassCourse.course_id == course_id
    ).first() is not None

    if not has_access:
        flash('您没有权限查看此课程', 'danger')
        return redirect(url_for('student_courses'))

    # 获取课程关联的所有班级
    course_classes = course.classes  # 使用定义的关系

    # 获取学生所在的班级（从课程关联的班级中筛选）
    student_classes = []
    for class_obj in course_classes:
        # 检查学生是否在这个班级中
        if ClassStudent.query.filter_by(class_id=class_obj.id, student_id=student_id).first():
            student_classes.append(class_obj)

    return render_template('courses/student_course_detail.html',
                           course=course,
                           course_classes=course_classes,  # 传递课程关联的所有班级
                           student_classes=student_classes)  # 传递学生所在的班级

# ==========================================
# 4. 班级管理功能
# ==========================================
@app.route('/')
@app.route('/teacherclass')
def teacherclass():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # 获取教师教授的课程
    courses = Course.query.filter_by(teacher_id=session['user_id']).all()

    # 获取教师负责的班级
    classes = Class.query.filter_by(head_teacher_id=session['user_id']).all()

    # 计算班级统计
    class_stats = []
    for class_item in classes:
        student_count = ClassStudent.query.filter_by(class_id=class_item.id).count()
        course_count = ClassCourse.query.filter_by(class_id=class_item.id).count()

        class_stats.append({
            'id': class_item.id,
            'name': class_item.class_name,
            'grade': class_item.grade,
            'major': class_item.major,
            'student_count': student_count,
            'course_count': course_count
        })

    return render_template('teacherclass.html',
                           courses=courses,
                           classes=classes,
                           class_stats=class_stats,
                           username=session['username'])

# 班级列表页
@app.route('/classes')
def class_list():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # 获取筛选参数
    grade = request.args.get('grade', '')
    major = request.args.get('major', '')

    # 构建查询
    query = Class.query

    if grade:
        query = query.filter(Class.grade == grade)
    if major:
        query = query.filter(Class.major.like(f'%{major}%'))

    # 获取所有班级并按年级分组
    classes = query.order_by(Class.grade.desc(), Class.create_time.desc()).all()

    # 分组数据
    grouped_classes = {}
    for class_item in classes:
        # 计算学生人数
        student_count = ClassStudent.query.filter_by(class_id=class_item.id).count()

        # 获取班主任信息
        head_teacher = None
        if class_item.head_teacher_id:
            head_teacher = User.query.get(class_item.head_teacher_id)

        if class_item.grade not in grouped_classes:
            grouped_classes[class_item.grade] = []

        grouped_classes[class_item.grade].append({
            'id': class_item.id,
            'class_name': class_item.class_name,
            'grade': class_item.grade,
            'major': class_item.major,
            'head_teacher': head_teacher.username if head_teacher else '未分配',
            'student_count': student_count,
            'create_time': class_item.create_time.strftime('%Y-%m-%d')
        })

    # 获取所有年级和专业用于筛选
    grades = db.session.query(Class.grade).distinct().order_by(Class.grade.desc()).all()
    majors = db.session.query(Class.major).distinct().all()

    return render_template('class/class_list.html',
                           grouped_classes=grouped_classes,
                           grades=[g[0] for g in grades],
                           majors=[m[0] for m in majors],
                           selected_grade=grade,
                           selected_major=major)


# 班级详情页
@app.route('/classes/<int:class_id>')
def class_detail(class_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    class_item = Class.query.get_or_404(class_id)

    # 获取班主任信息
    head_teacher = None
    if class_item.head_teacher_id:
        head_teacher = User.query.get(class_item.head_teacher_id)

    # 获取学生名单
    class_students = ClassStudent.query.filter_by(class_id=class_id).all()
    students = []
    for cs in class_students:
        student = User.query.get(cs.student_id)
        if student:
            students.append({
                'id': student.id,
                'username': student.username,
                'email': student.email,
                'department': student.department
            })

    # 获取关联课程
    class_courses = ClassCourse.query.filter_by(class_id=class_id).all()
    courses = []
    for cc in class_courses:
        course = Course.query.get(cc.course_id)
        if course:
            teacher = User.query.get(course.teacher_id)
            courses.append({
                'id': course.id,
                'course_name': course.course_name,
                'teacher': teacher.username if teacher else '未知',
                'credits': float(course.credits) if course.credits else 0
            })

    return render_template('class/class_detail.html',
                           class_item=class_item,
                           head_teacher=head_teacher,
                           students=students,
                           courses=courses,
                           student_count=len(students),
                           course_count=len(courses))


# 班级创建页路由
@app.route('/classes/create', methods=['GET', 'POST'])
def create_class():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    if request.method == 'POST':
        try:
            # 获取表单数据
            class_name = request.form.get('class_name')
            grade = request.form.get('grade')
            major = request.form.get('major')
            course_ids = request.form.getlist('course_ids')

            # 验证必填项
            if not class_name or not grade or not major:
                flash('请填写班级名称、年级和专业', 'error')
                return redirect(url_for('create_class'))

            # 创建班级，班主任固定为当前登录教师
            new_class = Class(
                class_name=class_name,
                grade=grade,
                major=major,
                head_teacher_id=session['user_id'],  # 使用当前登录教师的ID
                create_time=datetime.now()
            )

            db.session.add(new_class)
            db.session.flush()  # 获取新班级的ID

            # 关联课程
            for course_id in course_ids:
                if course_id:
                    class_course = ClassCourse(
                        class_id=new_class.id,
                        course_id=int(course_id)
                    )
                    db.session.add(class_course)

            db.session.commit()
            flash('班级创建成功', 'success')
            return redirect(url_for('class_list'))

        except Exception as e:
            db.session.rollback()
            flash(f'创建失败: {str(e)}', 'error')
            return redirect(url_for('create_class'))

    # GET请求：不再需要教师数据
    courses = Course.query.filter_by(status=1).all()

    return render_template('class/create_class.html',
                           courses=courses)

# 学生管理操作页
@app.route('/classes/<int:class_id>/manage-students', methods=['GET', 'POST'])
def manage_students(class_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    class_item = Class.query.get_or_404(class_id)

    if request.method == 'POST':
        action = request.form.get('action')

        if action == 'add_student':
            # 添加单个学生
            student_id = request.form.get('student_id')
            if student_id:
                student = User.query.filter_by(id=student_id, role='student').first()
                if not student:
                    flash('学生不存在或不是学生角色', 'info')
                elif ClassStudent.query.filter_by(class_id=class_id, student_id=student_id).first():
                    flash('该学生已在班级中', 'info')
                else:
                    class_student = ClassStudent(class_id=class_id, student_id=student_id)
                    db.session.add(class_student)
                    db.session.commit()
                    flash('学生添加成功', 'success')


        elif action == 'add_multiple':

            # 批量添加学生

            student_ids_str = request.form.get('student_ids', '').strip()

            if student_ids_str:

                # 处理多种分隔符：中文逗号、英文逗号、空格、换行等

                import re

                # 替换中文逗号为英文逗号

                student_ids_str = student_ids_str.replace('，', ',')

                student_ids_str = student_ids_str.replace('；', ',')

                student_ids_str = student_ids_str.replace(';', ',')

                # 分割字符串

                student_id_parts = re.split(r'[,;\s]+', student_ids_str)

                added_count = 0

                existed_count = 0

                invalid_count = 0

                for student_id_str in student_id_parts:

                    student_id_str = student_id_str.strip()

                    if not student_id_str:
                        continue

                    try:

                        student_id = int(student_id_str)

                        student = User.query.filter_by(id=student_id, role='student').first()

                        if student:

                            if not ClassStudent.query.filter_by(class_id=class_id, student_id=student_id).first():

                                class_student = ClassStudent(class_id=class_id, student_id=student_id)

                                db.session.add(class_student)

                                added_count += 1

                            else:

                                existed_count += 1

                        else:

                            invalid_count += 1

                    except ValueError:

                        invalid_count += 1

                db.session.commit()

                if added_count > 0 or existed_count > 0 or invalid_count > 0:

                    flash(f'处理完成：成功添加{added_count}名学生，{existed_count}名已存在，{invalid_count}名无效学号',
                          'info')

                else:

                    flash('请输入有效的学号', 'info')


        elif action == 'remove_student':

            # 优先尝试获取单独删除的 ID (来自按钮的 value)

            student_id = request.form.get('single_remove_id')

            # 如果没拿到，再尝试获取隐藏域里的 ID (兼容原逻辑)

            if not student_id:
                student_id = request.form.get('remove_student_id')

            if student_id:

                class_student = ClassStudent.query.filter_by(class_id=class_id, student_id=student_id).first()

                if class_student:
                    db.session.delete(class_student)

                    db.session.commit()

                    flash('学生移除成功', 'success')

        elif action == 'remove_multiple':
            # 批量移除学生
            student_ids = request.form.getlist('selected_students')
            if student_ids:
                for student_id in student_ids:
                    class_student = ClassStudent.query.filter_by(class_id=class_id, student_id=student_id).first()
                    if class_student:
                        db.session.delete(class_student)

                db.session.commit()
                flash(f'成功移除{len(student_ids)}名学生', 'success')

        return redirect(url_for('manage_students', class_id=class_id))

    # GET请求：获取班级学生信息
    class_students = ClassStudent.query.filter_by(class_id=class_id).all()
    students = []
    for cs in class_students:
        student = User.query.get(cs.student_id)
        if student:
            students.append({
                'id': student.id,
                'username': student.username,
                'email': student.email,
                'department': student.department,
                'created_at': student.created_at.strftime('%Y-%m-%d') if student.created_at else ''
            })

    # 获取不在该班级的学生（用于添加）
    all_students = User.query.filter_by(role='student', status=1).all()
    available_students = [
        {'id': s.id, 'username': s.username, 'email': s.email}
        for s in all_students
        if s.id not in [st['id'] for st in students]
    ]

    return render_template('class/manage_students.html',
                           class_item=class_item,
                           students=students,
                           available_students=available_students,
                           student_count=len(students))


# 编辑班级信息
@app.route('/classes/<int:class_id>/edit', methods=['GET', 'POST'])
def edit_class(class_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    class_item = Class.query.get_or_404(class_id)

    if request.method == 'POST':
        try:
            class_item.class_name = request.form.get('class_name')
            class_item.grade = request.form.get('grade')
            class_item.major = request.form.get('major')
            # 保持班主任为当前登录教师，不接收表单中的head_teacher_id

            # 更新关联课程
            ClassCourse.query.filter_by(class_id=class_id).delete()
            course_ids = request.form.getlist('course_ids')
            for course_id in course_ids:
                if course_id:
                    class_course = ClassCourse(class_id=class_id, course_id=int(course_id))
                    db.session.add(class_course)

            db.session.commit()
            flash('班级信息更新成功', 'success')
            return redirect(url_for('class_detail', class_id=class_id))

        except Exception as e:
            db.session.rollback()
            flash(f'更新失败: {str(e)}', 'error')

    # GET请求：获取当前数据和选项
    # 不再获取所有教师列表，因为班主任固定为当前登录教师
    current_teacher = User.query.get(session['user_id'])  # 获取当前登录教师
    courses = Course.query.filter_by(status=1).all()

    # 获取当前关联的课程ID
    current_course_ids = [cc.course_id for cc in ClassCourse.query.filter_by(class_id=class_id).all()]

    return render_template('class/edit_class.html',
                           class_item=class_item,
                           current_teacher=current_teacher,  # 传递当前教师
                           courses=courses,
                           current_course_ids=current_course_ids)


# 删除班级
@app.route('/classes/<int:class_id>/delete', methods=['POST'])
def delete_class(class_id):
    print(f"收到删除请求，班级ID: {class_id}")
    print(f"用户ID: {session.get('user_id')}")

    if 'user_id' not in session:
        print("用户未登录")
        return jsonify({'success': False, 'message': '请先登录'}), 401

    try:
        print(f"开始删除班级 {class_id}")

        # 删除关联数据
        print("删除班级学生关联...")
        ClassStudent.query.filter_by(class_id=class_id).delete()

        print("删除班级课程关联...")
        ClassCourse.query.filter_by(class_id=class_id).delete()

        # 删除班级
        print("获取班级对象...")
        class_item = Class.query.get_or_404(class_id)
        print(f"删除班级: {class_item.class_name}")
        db.session.delete(class_item)

        print("提交数据库事务...")
        db.session.commit()
        print("删除成功")

        return jsonify({'success': True, 'message': '班级删除成功'})

    except Exception as e:
        print(f"删除失败，错误: {str(e)}")
        import traceback
        traceback.print_exc()  # 打印完整的错误堆栈
        db.session.rollback()
        return jsonify({'success': False, 'message': f'删除失败: {str(e)}'})
# 搜索学生API
@app.route('/api/search-students')
def search_students():
    if 'user_id' not in session:
        return jsonify([])

    query = request.args.get('q', '')

    if not query:
        return jsonify([])

    # 搜索学生
    students = User.query.filter(
        User.role == 'student',
        User.status == 1,
        (User.id.like(f'%{query}%') | User.username.contains(query))
    ).limit(10).all()

    result = [{'id': s.id, 'username': s.username, 'email': s.email} for s in students]
    return jsonify(result)


# 导出学生名单
@app.route('/classes/<int:class_id>/export-students')
def export_students(class_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # 获取学生数据
    class_students = ClassStudent.query.filter_by(class_id=class_id).all()
    students = []
    for cs in class_students:
        student = User.query.get(cs.student_id)
        if student:
            students.append({
                '学号': student.id,
                '姓名': student.username,
                '邮箱': student.email,
                '学院': student.department,
                '注册时间': student.created_at.strftime('%Y-%m-%d') if student.created_at else ''
            })

    # 创建CSV
    output = io.StringIO()
    writer = csv.DictWriter(output, fieldnames=['学号', '姓名', '邮箱', '学院', '注册时间'])
    writer.writeheader()
    writer.writerows(students)

    response = make_response(output.getvalue())
    response.headers['Content-Disposition'] = f'attachment; filename=class_{class_id}_students.csv'
    response.headers['Content-type'] = 'text/csv; charset=utf-8'
    return response



# ==========================================
# 6. 作业管理模块
# ==========================================

@app.route('/assignments')
def list_assignments():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    teacher_id = session['user_id']
    now = datetime.now()

    courses = Course.query.filter_by(teacher_id=teacher_id).all()
    teacher_course_ids = [c.id for c in courses]
    query = Assignment.query.filter(Assignment.course_id.in_(teacher_course_ids))

    course_id = request.args.get('course_id')
    status_filter = request.args.get('status')

    if course_id and course_id.isdigit():
        query = query.filter(Assignment.course_id == int(course_id))

    if status_filter and status_filter.isdigit():
        status_filter = int(status_filter)
        query = query.filter(Assignment.status == status_filter)

    assignments = query.order_by(Assignment.deadline.desc()).all()

    for assignment in assignments:
        assignment.course = Course.query.get(assignment.course_id)
        assignment.class_info = Class.query.get(assignment.class_id) if assignment.class_id else None
        assignment.submitted_count = AssignmentSubmission.query.filter_by(
            assignment_id=assignment.id
        ).count()

        if assignment.class_id:
            assignment.total_students = ClassStudent.query.filter_by(
                class_id=assignment.class_id
            ).count()
        else:
            assignment.total_students = 0

    return render_template('assignments/teacher_list.html',
                           assignments=assignments,
                           courses=courses)

@app.route('/assignments/create', methods=['GET', 'POST'])
def create_assignment():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    teacher_id = session['user_id']

    if request.method == 'POST':
        title = request.form.get('title')
        course_id = request.form.get('course_id')
        requirements = request.form.get('requirements')
        deadline_str = request.form.get('deadline')
        class_ids = request.form.getlist('class_ids')

        if not all([title, course_id, requirements, deadline_str]) or not class_ids:
            flash('请填写完整信息')
            return redirect(url_for('create_assignment'))

        course = Course.query.get(course_id)
        if not course or int(course.teacher_id) != int(teacher_id):
            flash('无权操作此课程')
            return redirect(url_for('create_assignment'))

        deadline = datetime.strptime(deadline_str.replace('T', ' '), '%Y-%m-%d %H:%M')

        attachment_url = None

        if 'attachment' in request.files:
            file = request.files['attachment']
            if file and file.filename:
                # 使用与第二段代码相同的文件名处理方法
                def safe_chinese_name(filename):
                    if not filename:
                        return ""
                    import re
                    # 只移除危险字符，保留中文字符
                    filename = re.sub(r'[\\/*?:"<>|]', '_', filename)
                    return filename

                original_filename = safe_chinese_name(file.filename)

                if original_filename:
                    # 方法1：直接使用原始文件名（可能覆盖同名文件）
                    filename = original_filename

                    # # 方法2：添加课程ID前缀防止重名
                    # filename = f"{course_id}_{original_filename}"

                    # 方法3：检查文件是否已存在，如果存在则添加时间戳后缀
                    save_path = os.path.join(
                        app.config['UPLOAD_ASSIGNMENT_FOLDER'],
                        filename
                    )

                    # 如果文件已存在，添加时间戳后缀
                    counter = 1
                    while os.path.exists(save_path):
                        name_without_ext, extension = os.path.splitext(original_filename)
                        if extension:
                            filename = f"{course_id}_{name_without_ext}_{counter}{extension}"
                        else:
                            filename = f"{course_id}_{original_filename}_{counter}"
                        save_path = os.path.join(
                            app.config['UPLOAD_ASSIGNMENT_FOLDER'],
                            filename
                        )
                        counter += 1

                    # 确保目录存在
                    os.makedirs(os.path.dirname(save_path), exist_ok=True)

                    # 保存文件
                    file.save(save_path)

                    # 保存访问路径
                    attachment_url = f"/static/uploads/assignments/{filename}"
        for class_id in class_ids:
            assignment = Assignment(
                course_id=course_id,
                class_id=class_id,
                title=title,
                requirements=requirements,
                attachment_url=attachment_url,
                deadline=deadline,
                status=1 if datetime.now() <= deadline else 0
            )
            db.session.add(assignment)

        db.session.commit()
        flash('作业发布成功！')
        return redirect(url_for('list_assignments'))

    courses = Course.query.filter_by(teacher_id=teacher_id).all()
    return render_template('assignments/teacher_create.html', courses=courses)



@app.route('/assignments/<int:assignment_id>')
def assignment_detail(assignment_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    assignment = Assignment.query.get_or_404(assignment_id)

    course = Course.query.get(assignment.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        flash('无权查看此作业')
        return redirect(url_for('list_assignments'))

    assignment.course = course
    assignment.class_info = Class.query.get(assignment.class_id) if assignment.class_id else None

    students = []
    if assignment.class_id:
        class_students = ClassStudent.query.filter_by(class_id=assignment.class_id).all()

        for cs in class_students:
            student = User.query.get(cs.student_id)
            if student and student.role == 'student':
                submission = AssignmentSubmission.query.filter_by(
                    assignment_id=assignment_id,
                    student_id=student.id
                ).first()

                students.append({
                    'id': student.id,
                    'username': student.username,
                    'submission': submission
                })

    assignment.submitted_count = AssignmentSubmission.query.filter_by(
        assignment_id=assignment_id
    ).count()

    assignment.total_students = len(students)

    return render_template('assignments/teacher_detail.html',
                           assignment=assignment,
                           students=students,
                           total_students=assignment.total_students)


@app.route('/assignments/<int:assignment_id>/grade/<int:student_id>', methods=['GET', 'POST'])
def grade_assignment(assignment_id, student_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    assignment = Assignment.query.get_or_404(assignment_id)

    course = Course.query.get(assignment.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        flash('无权批改此作业')
        return redirect(url_for('list_assignments'))

    student = User.query.get_or_404(student_id)
    submission = AssignmentSubmission.query.filter_by(
        assignment_id=assignment_id,
        student_id=student_id
    ).first()

    if request.method == 'POST':
        if not submission:
            flash('该学生尚未提交作业')
            return redirect(url_for('assignment_detail', assignment_id=assignment_id))

        score = request.form.get('score')
        comment = request.form.get('comment')

        if not score or not score.isdigit():
            flash('请输入有效的分数')
            return redirect(request.url)

        score = int(score)
        if not 0 <= score <= 100:
            flash('分数必须在0-100之间')
            return redirect(request.url)

        submission.score = score
        submission.comment = comment
        submission.status = 1
        db.session.commit()

        flash('批改结果已保存')
        return redirect(url_for('assignment_detail', assignment_id=assignment_id))

    assignment.course = course

    return render_template('assignments/teacher_grade.html',
                           assignment=assignment,
                           student=student,
                           submission=submission)


@app.route('/assignments/<int:assignment_id>/delete', methods=['POST'])
def delete_assignment(assignment_id):
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': '未登录'})

    assignment = Assignment.query.get_or_404(assignment_id)

    course = Course.query.get(assignment.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        return jsonify({'success': False, 'message': '无权删除'})

    try:
        AssignmentSubmission.query.filter_by(assignment_id=assignment_id).delete()
        db.session.delete(assignment)
        db.session.commit()

        return jsonify({'success': True, 'message': '删除成功'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'删除失败: {str(e)}'})


@app.route('/api/assignment_stats/<int:assignment_id>')
def api_assignment_stats(assignment_id):
    if 'user_id' not in session:
        return jsonify({'success': False})

    assignment = Assignment.query.get(assignment_id)
    if not assignment:
        return jsonify({'success': False})

    course = Course.query.get(assignment.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        return jsonify({'success': False})

    total = AssignmentSubmission.query.filter_by(assignment_id=assignment_id).count()
    graded = AssignmentSubmission.query.filter_by(assignment_id=assignment_id, status=1).count()

    scores = db.session.query(AssignmentSubmission.score).filter_by(
        assignment_id=assignment_id, status=1
    ).all()

    score_distribution = {
        '0-59': len([s for s in scores if s[0] is not None and s[0] < 60]),
        '60-79': len([s for s in scores if s[0] is not None and 60 <= s[0] < 80]),
        '80-100': len([s for s in scores if s[0] is not None and s[0] >= 80])
    }

    return jsonify({
        'success': True,
        'data': {
            'total_submissions': total,
            'graded': graded,
            'score_distribution': score_distribution
        }
    })


# ==========================================
# 8. 学生端作业管理模块
# ==========================================

@app.route('/student/assignments')
def student_list_assignments():
    """学生查看作业列表（支持课程 + 状态筛选）"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    student_id = session['user_id']
    now = datetime.now()

    # 学生所在班级
    class_ids = [
        sc.class_id for sc in
        ClassStudent.query.filter_by(student_id=student_id).all()
    ]

    if not class_ids:
        return render_template(
            'assignments/student_list.html',
            assignments=[],
            courses=[],
            now=now,
            total_pages=0,
            page=1
        )

    # ========== 基础查询 ==========
    query = Assignment.query.filter(
        Assignment.class_id.in_(class_ids)
    )

    # ========== 课程筛选 ==========
    course_id = request.args.get('course_id')
    if course_id and course_id.isdigit():
        query = query.filter(Assignment.course_id == int(course_id))

    # 先取出所有（用于计算状态）
    assignments_all = query.order_by(Assignment.deadline.desc()).all()

    # 学生提交记录
    submissions = AssignmentSubmission.query.filter_by(
        student_id=student_id
    ).all()
    submission_map = {s.assignment_id: s for s in submissions}

    # ========== 计算状态 + 状态筛选 ==========
    status_filter = request.args.get('status')
    filtered = []

    for a in assignments_all:
        submission = submission_map.get(a.id)

        # 动态计算状态
        if submission:
            a.status = 3  # 已提交
        elif now < a.deadline:
            a.status = 1  # 进行中
        else:
            a.status = 2  # 已截止

        # 按状态筛选
        if status_filter:
            if str(a.status) != status_filter:
                # 未提交（status=4）
                if status_filter == '4' and not submission:
                    pass
                else:
                    continue

        # 补充前端所需字段
        a.submission = submission
        a.course = Course.query.get(a.course_id)

        a.submitted_count = AssignmentSubmission.query.filter_by(
            assignment_id=a.id
        ).count()

        a.total_students = ClassStudent.query.filter_by(
            class_id=a.class_id
        ).count()

        filtered.append(a)

    # ========== 分页 ==========
    page = int(request.args.get('page', 1))
    per_page = 6
    total = len(filtered)
    total_pages = (total + per_page - 1) // per_page

    start = (page - 1) * per_page
    end = start + per_page
    assignments = filtered[start:end]

    # 学生可选课程
    courses = Course.query.join(ClassCourse, Course.id == ClassCourse.course_id) \
        .filter(ClassCourse.class_id.in_(class_ids)) \
        .distinct() \
        .all()

    return render_template(
        'assignments/student_list.html',
        assignments=assignments,
        courses=courses,
        now=now,
        total_pages=total_pages,
        page=page,
        course_id=course_id,
        status_filter=status_filter
    )



@app.route('/student/assignments/<int:assignment_id>')
def student_assignment_detail(assignment_id):
    """学生查看作业详情"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    student_id = session['user_id']

    # 获取作业
    assignment = Assignment.query.get_or_404(assignment_id)

    # 检查学生是否有权限查看（是否在对应班级）
    if not ClassStudent.query.filter_by(
            class_id=assignment.class_id,
            student_id=student_id
    ).first():
        flash('您无权查看此作业')
        return redirect(url_for('student_list_assignments'))

    # 获取课程信息
    assignment.course = Course.query.get(assignment.course_id)

    # 获取教师信息
    assignment.teacher = User.query.get(assignment.course.teacher_id)

    # 获取学生提交
    submission = AssignmentSubmission.query.filter_by(
        assignment_id=assignment_id,
        student_id=student_id
    ).first()

    # 设置作业状态
    now = datetime.now()
    if now < assignment.deadline and assignment.deadline > now:
        assignment.status = 1  # 进行中
    elif now >= assignment.deadline:
        assignment.status = 2  # 已截止
    else:
        assignment.status = 0  # 未开始

    # 计算剩余时间
    remaining = assignment.deadline - now
    remaining_days = remaining.days
    remaining_hours = remaining.seconds // 3600

    # 统计提交人数
    assignment.submitted_count = AssignmentSubmission.query.filter_by(
        assignment_id=assignment_id
    ).count()

    # 获取班级总人数
    assignment.total_students = ClassStudent.query.filter_by(
        class_id=assignment.class_id
    ).count()

    return render_template('assignments/student_detail.html',
                           assignment=assignment,
                           submission=submission,
                           now=now,
                           remaining_days=remaining_days,
                           remaining_hours=remaining_hours)


@app.route('/student/assignments/<int:assignment_id>/submit', methods=['GET', 'POST'])
def student_submit_assignment(assignment_id):
    """学生提交作业"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    student_id = session['user_id']

    # 获取作业
    assignment = Assignment.query.get_or_404(assignment_id)

    # 检查学生是否有权限提交
    if not ClassStudent.query.filter_by(
            class_id=assignment.class_id,
            student_id=student_id
    ).first():
        flash('您无权提交此作业')
        return redirect(url_for('student_list_assignments'))

    # 检查作业是否在进行中
    now = datetime.now()
    if now > assignment.deadline:
        flash('作业已截止，无法提交')
        return redirect(url_for('student_assignment_detail', assignment_id=assignment_id))

    if now < assignment.deadline and assignment.deadline > now:
        assignment.status = 1  # 进行中
    else:
        assignment.status = 0

    # 计算剩余时间
    remaining = assignment.deadline - now
    remaining_days = remaining.days
    remaining_hours = remaining.seconds // 3600

    # 获取课程和教师信息
    assignment.course = Course.query.get(assignment.course_id)
    assignment.teacher = User.query.get(assignment.course.teacher_id)

    # 获取之前的提交记录
    submission = AssignmentSubmission.query.filter_by(
        assignment_id=assignment_id,
        student_id=student_id
    ).first()

    if request.method == 'POST':
        content = request.form.get('content', '').strip()
        attachment = request.files.get('attachment')

        # 验证：至少要有内容或附件
        if not content and not attachment:
            flash('请至少填写文本内容或上传文件')
            return redirect(request.url)

        attachment_url = None

        # 处理附件上传 - 修复文件名生成
        if attachment and attachment.filename:
            # 获取安全的原始文件名
            original_filename = secure_filename(attachment.filename)

            # 处理附件上传 - 修改：使用原始文件名
            if attachment and attachment.filename:
                # 改为：
                def safe_chinese_name(filename):
                    if not filename:
                        return ""
                    import re
                    # 只移除危险字符，保留中文字符
                    filename = re.sub(r'[\\/*?:"<>|]', '_', filename)
                    return filename

                original_filename = safe_chinese_name(attachment.filename)

                if original_filename:
                    # 方法1：直接使用原始文件名（可能覆盖同名文件）
                    filename = original_filename

                    # # 方法2：添加学号前缀防止重名
                    # filename = f"{student_id}_{original_filename}"

                    # 方法3：检查文件是否已存在，如果存在则添加时间戳后缀
                    save_path = os.path.join(
                        app.config['UPLOAD_ASSIGNMENT_FOLDER'],
                        filename
                    )

                    # 如果文件已存在，添加时间戳后缀
                    counter = 1
                    while os.path.exists(save_path):
                        name_without_ext, extension = os.path.splitext(original_filename)
                        if extension:
                            filename = f"{student_id}_{name_without_ext}_{counter}{extension}"
                        else:
                            filename = f"{student_id}_{original_filename}_{counter}"
                        save_path = os.path.join(
                            app.config['UPLOAD_ASSIGNMENT_FOLDER'],
                            filename
                        )
                        counter += 1

                    # 确保目录存在
                    os.makedirs(os.path.dirname(save_path), exist_ok=True)

                    # 保存文件
                    attachment.save(save_path)

                    # 保存访问路径
                    attachment_url = f"/static/uploads/assignments/{filename}"

        # 更新或创建提交记录
        if submission:
            # 更新现有提交
            submission.content = content
            if attachment_url:
                # 如果有新附件，删除旧附件
                if submission.attachment_url:
                    old_path = os.path.join(
                        BASE_DIR,
                        'static',
                        submission.attachment_url.lstrip('/static/')
                    )
                    try:
                        if os.path.exists(old_path):
                            os.remove(old_path)
                    except Exception as e:
                        app.logger.error(f"删除旧附件失败: {e}")

                submission.attachment_url = attachment_url
            submission.submit_time = now
            submission.status = 0  # 已提交，待批改
            flash('作业已重新提交')
        else:
            # 创建新提交
            submission = AssignmentSubmission(
                assignment_id=assignment_id,
                student_id=student_id,
                content=content,
                attachment_url=attachment_url,
                submit_time=now,
                status=0,
                score=None,
                comment=None
            )
            db.session.add(submission)
            flash('作业提交成功')

        db.session.commit()
        return redirect(url_for('student_assignment_detail', assignment_id=assignment_id))

    return render_template('assignments/student_submit.html',
                           assignment=assignment,
                           submission=submission,
                           remaining_days=remaining_days,
                           remaining_hours=remaining_hours)


@app.route('/student/submissions/<int:assignment_id>')
def student_submission_detail(assignment_id):
    """学生查看自己的提交详情"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    student_id = session['user_id']

    # 获取作业
    assignment = Assignment.query.get_or_404(assignment_id)

    # 检查学生是否有权限查看
    if not ClassStudent.query.filter_by(
            class_id=assignment.class_id,
            student_id=student_id
    ).first():
        flash('您无权查看此作业')
        return redirect(url_for('student_list_assignments'))

    # 获取提交记录
    submission = AssignmentSubmission.query.filter_by(
        assignment_id=assignment_id,
        student_id=student_id
    ).first_or_404()

    # 获取课程和教师信息
    assignment.course = Course.query.get(assignment.course_id)
    assignment.teacher = User.query.get(assignment.course.teacher_id)

    # 计算剩余时间
    now = datetime.now()
    remaining = assignment.deadline - now
    remaining_days = remaining.days
    remaining_hours = remaining.seconds // 3600

    return render_template('assignments/student_submission_detail.html',
                           assignment=assignment,
                           submission=submission,
                           remaining_days=remaining_days,
                           remaining_hours=remaining_hours)




# ==========================================
# 9. 自定义模板过滤器
# ==========================================

@app.template_filter('nl2br')
def nl2br_filter(s):
    """将换行符转换为<br>标签"""
    if not s:
        return ''
    return s.replace('\n', '<br>\n')





# ==========================================
# 10. 学生端实验管理模块
# ==========================================
@app.context_processor
def inject_now():
    """向所有模板注入当前时间"""
    return {'now': datetime.now()}


UPLOAD_LAB_FOLDER = os.path.join(BASE_DIR, 'static', 'uploads', 'labs')
os.makedirs(UPLOAD_LAB_FOLDER, exist_ok=True)
app.config['UPLOAD_LAB_FOLDER'] = UPLOAD_LAB_FOLDER


@app.route('/student/labs')
def student_list_labs():
    """学生查看实验列表（支持课程 + 状态筛选）"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    student_id = session['user_id']
    now = datetime.now()

    # 学生所在班级
    class_ids = [
        sc.class_id for sc in
        ClassStudent.query.filter_by(student_id=student_id).all()
    ]

    if not class_ids:
        return render_template(
            'labs/student_list.html',
            labs=[],
            courses=[],
            lab_types=[],
            total_pages=0,
            page=1,
            course_id=None,
            lab_type=None,
            status_filter=None
        )

    # ========== 基础查询 ==========
    query = Lab.query.filter(
        Lab.course_id.in_(
            db.session.query(ClassCourse.course_id)
            .filter(ClassCourse.class_id.in_(class_ids))
            .subquery()
        )
    )

    # ========== 课程筛选 ==========
    course_id = request.args.get('course_id')
    if course_id and course_id.isdigit():
        query = query.filter(Lab.course_id == int(course_id))

    # 实验类型筛选
    lab_type = request.args.get('lab_type')
    if lab_type:
        query = query.filter(Lab.lab_type == lab_type)

    # 先取出所有（用于计算状态）
    labs_all = query.order_by(Lab.deadline.desc()).all()

    # 学生提交记录
    submissions = LabSubmission.query.filter_by(
        student_id=student_id
    ).all()
    submission_map = {s.lab_id: s for s in submissions}

    # ========== 状态筛选 ==========
    status_filter = request.args.get('status')
    filtered = []

    for lab in labs_all:
        submission = submission_map.get(lab.id)

        # 动态计算状态（1:进行中, 2:已截止, 3:已提交, 4:未提交）
        if submission:
            lab.status = 3  # 已提交
        elif now < lab.deadline:
            lab.status = 1  # 进行中
        else:
            lab.status = 2  # 已截止

        # 按状态筛选
        if status_filter:
            if str(lab.status) != status_filter:
                # 未提交（status=4）的处理
                if status_filter == '4' and not submission:
                    pass
                else:
                    continue

        # 补充前端所需字段
        lab.submission = submission
        lab.course = Course.query.get(lab.course_id)

        # 统计提交人数
        lab.submitted_count = LabSubmission.query.filter_by(
            lab_id=lab.id
        ).count()

        # 获取班级总人数（通过课程关联的班级）
        total_students = db.session.query(ClassStudent).join(
            ClassCourse, ClassCourse.class_id == ClassStudent.class_id
        ).filter(
            ClassCourse.course_id == lab.course_id,
            ClassStudent.class_id.in_(class_ids)
        ).count()
        lab.total_students = total_students or 0

        filtered.append(lab)

    # ========== 分页 ==========
    page = int(request.args.get('page', 1))
    per_page = 6
    total = len(filtered)
    total_pages = (total + per_page - 1) // per_page

    start = (page - 1) * per_page
    end = start + per_page
    labs = filtered[start:end]

    # 学生可选课程
    courses = Course.query.join(ClassCourse, Course.id == ClassCourse.course_id) \
        .filter(ClassCourse.class_id.in_(class_ids)) \
        .distinct() \
        .all()

    # 获取所有实验类型
    lab_types = db.session.query(Lab.lab_type).distinct().all()
    lab_types = [lt[0] for lt in lab_types if lt[0]]

    return render_template(
        'labs/student_list.html',
        labs=labs,
        courses=courses,
        lab_types=lab_types,
        total_pages=total_pages,
        page=page,
        course_id=course_id,
        lab_type=lab_type,
        status_filter=status_filter
    )


@app.route('/student/labs/<int:lab_id>')
def student_lab_detail(lab_id):
    """学生查看实验详情"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    student_id = session['user_id']
    now = datetime.now()

    # 获取实验
    lab = Lab.query.get_or_404(lab_id)

    # 检查学生是否有权限查看（是否在对应课程的班级）
    class_ids = [
        sc.class_id for sc in
        ClassStudent.query.filter_by(student_id=student_id).all()
    ]

    if not class_ids:
        flash('您无权查看此实验')
        return redirect(url_for('student_list_labs'))

    # 检查实验课程是否关联到学生所在班级
    course_classes = ClassCourse.query.filter_by(course_id=lab.course_id).all()
    accessible = any(cc.class_id in class_ids for cc in course_classes)

    if not accessible:
        flash('您无权查看此实验')
        return redirect(url_for('student_list_labs'))

    # 获取课程信息
    lab.course = Course.query.get(lab.course_id)

    # 获取教师信息
    lab.teacher = User.query.get(lab.course.teacher_id)

    # 获取学生提交
    submission = LabSubmission.query.filter_by(
        lab_id=lab_id,
        student_id=student_id
    ).first()

    # 设置实验状态（1:进行中, 2:已截止）
    if now < lab.deadline:
        lab.status = 1
    else:
        lab.status = 2

    # 计算剩余时间
    remaining = lab.deadline - now
    remaining_days = remaining.days
    remaining_hours = remaining.seconds // 3600

    # 统计提交人数
    lab.submitted_count = LabSubmission.query.filter_by(
        lab_id=lab_id
    ).count()

    # 获取班级总人数
    lab.total_students = db.session.query(ClassStudent).join(
        ClassCourse, ClassCourse.class_id == ClassStudent.class_id
    ).filter(
        ClassCourse.course_id == lab.course_id,
        ClassStudent.class_id.in_(class_ids)
    ).count()

    return render_template('labs/student_detail.html',
                           lab=lab,
                           submission=submission,
                           remaining_days=remaining_days,
                           remaining_hours=remaining_hours)


@app.route('/student/labs/<int:lab_id>/submit', methods=['GET', 'POST'])
def student_submit_lab(lab_id):
    """学生提交实验（代码和附件至少一个不为空）"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    student_id = session['user_id']
    now = datetime.now()

    # 获取实验
    lab = Lab.query.get_or_404(lab_id)

    # 检查学生是否有权限提交（原有注释保留）
    class_ids = [
        sc.class_id for sc in
        ClassStudent.query.filter_by(student_id=student_id).all()
    ]

    # if not class_ids:
    #     flash('您无权提交此实验')
    #     return redirect(url_for('student_list_labs'))
    #
    # # 检查实验课程是否关联到学生所在班级
    # course_classes = ClassCourse.query.filter_by(course_id=lab.course_id).all()
    # accessible = any(cc.class_id in class_ids for cc in course_classes)
    #
    # if not accessible:
    #     flash('您无权提交此实验')
    #     return redirect(url_for('student_list_labs'))

    # 检查实验是否在进行中
    if now > lab.deadline:
        flash('实验已截止，无法提交')
        return redirect(url_for('student_lab_detail', lab_id=lab_id))

    # 计算剩余时间
    remaining = lab.deadline - now
    remaining_days = remaining.days
    remaining_hours = remaining.seconds // 3600

    # 获取课程和教师信息
    lab.course = Course.query.get(lab.course_id)
    lab.teacher = User.query.get(lab.course.teacher_id)

    # 获取之前的提交记录
    submission = LabSubmission.query.filter_by(
        lab_id=lab_id,
        student_id=student_id
    ).first()

    if request.method == 'POST':
        # 获取数据
        code = request.form.get('code', '').strip()
        attachment = request.files.get('attachment')
        attachment_url = None

        # ========== 核心验证：代码和附件至少一个不为空 ==========
        has_code = len(code) > 0
        has_attachment = attachment and attachment.filename and len(attachment.filename) > 0

        if not has_code and not has_attachment:
            flash('代码和实验报告附件不能同时为空，请至少填写一项后提交！')
            return redirect(request.url)

        # 处理附件上传（实验报告）
        if has_attachment:
            filename = secure_filename(attachment.filename)
            if filename:
                # 生成唯一文件名
                ext = os.path.splitext(filename)[1]
                unique_name = f"lab_{lab_id}_{student_id}_{int(now.timestamp())}_{filename}"

                save_path = os.path.join(
                    app.config['UPLOAD_LAB_FOLDER'],
                    unique_name
                )

                # 确保目录存在
                os.makedirs(os.path.dirname(save_path), exist_ok=True)

                attachment.save(save_path)

                # 保存访问路径
                attachment_url = f"/static/uploads/labs/{unique_name}"

        # 更新或创建提交记录
        if submission:
            # 更新现有提交
            submission.code = code
            if attachment_url:
                # 如果有新附件，删除旧附件
                if submission.attachment_url:
                    old_path = os.path.join(
                        BASE_DIR,
                        'static',
                        submission.attachment_url.lstrip('/static/')
                    )
                    try:
                        if os.path.exists(old_path):
                            os.remove(old_path)
                    except Exception as e:
                        app.logger.error(f"删除旧附件失败: {e}")

                submission.attachment_url = attachment_url
            submission.submit_time = now
            # 重置分数和评语（等待教师重新评分，-1表示未批改）
            submission.score = -1
            submission.comment = ""
            flash('实验已重新提交')
        else:
            # 创建新提交
            submission = LabSubmission(
                lab_id=lab_id,
                student_id=student_id,
                code=code,
                attachment_url=attachment_url,
                submit_time=now,
                score=-1,  # 初始分数为-1，表示未批改
                comment=""  # 初始评语为空
            )
            db.session.add(submission)
            flash('实验提交成功')

        db.session.commit()

        return redirect(url_for('student_lab_submission_detail',
                                lab_id=lab_id,
                                submission_id=submission.id))
    return render_template('labs/student_submit.html',
                           lab=lab,
                           submission=submission,
                           remaining_days=remaining_days,
                           remaining_hours=remaining_hours)


@app.route('/student/labs/<int:lab_id>/submissions/<int:submission_id>')
def student_lab_submission_detail(lab_id, submission_id):
    """学生查看实验提交详情（仅展示代码和附件，无评测结果）"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    student_id = session['user_id']
    now = datetime.now()

    # 获取实验
    lab = Lab.query.get_or_404(lab_id)

    # 检查学生是否有权限查看
    class_ids = [
        sc.class_id for sc in
        ClassStudent.query.filter_by(student_id=student_id).all()
    ]

    course_classes = ClassCourse.query.filter_by(course_id=lab.course_id).all()
    accessible = any(cc.class_id in class_ids for cc in course_classes)

    if not accessible:
        flash('您无权查看此实验')
        return redirect(url_for('student_list_labs'))

    # 获取提交记录
    submission = LabSubmission.query.filter_by(
        id=submission_id,
        lab_id=lab_id,
        student_id=student_id
    ).first_or_404()

    # 获取课程和教师信息
    lab.course = Course.query.get(lab.course_id)
    lab.teacher = User.query.get(lab.course.teacher_id)

    # 计算剩余时间
    remaining = lab.deadline - now
    remaining_days = remaining.days
    remaining_hours = remaining.seconds // 3600

    return render_template('labs/student_submission_detail.html',
                           lab=lab,
                           submission=submission,
                           remaining_days=remaining_days,
                           remaining_hours=remaining_hours)


@app.route('/student/labs/submissions/<int:submission_id>/delete', methods=['POST'])
def delete_lab_submission(submission_id):
    """学生删除自己的实验提交（在截止时间前）"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': '未登录'})

    student_id = session['user_id']

    submission = LabSubmission.query.get_or_404(submission_id)

    # 检查是否是自己的提交
    if int(submission.student_id) != int(student_id):
        return jsonify({'success': False, 'message': '无权删除'})

    # 检查实验是否已截止
    lab = Lab.query.get(submission.lab_id)
    if datetime.now() > lab.deadline:
        return jsonify({'success': False, 'message': '实验已截止，不能删除提交'})

    try:
        # 删除附件文件（如果有）
        if submission.attachment_url:
            file_path = os.path.join(
                BASE_DIR,
                'static',
                submission.attachment_url.lstrip('/static/')
            )
            try:
                if os.path.exists(file_path):
                    os.remove(file_path)
            except Exception as e:
                app.logger.error(f"删除附件文件失败: {e}")

        db.session.delete(submission)
        db.session.commit()

        return jsonify({'success': True, 'message': '提交已删除'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'删除失败: {str(e)}'})


# ==========================================
# 11. 在线评测模块
# ==========================================

@app.route('/api/judge', methods=['POST'])
def judge_code():
    """在线评测代码（不保存到数据库）"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': '未登录'})

    try:
        data = request.get_json()
        lab_id = data.get('lab_id')
        code = data.get('code')

        if not lab_id or not code:
            return jsonify({'success': False, 'message': '参数不完整'})

        # 获取实验信息
        lab = Lab.query.get(lab_id)
        if not lab:
            return jsonify({'success': False, 'message': '实验不存在'})

        # 检查学生权限
        student_id = session['user_id']
        class_ids = [sc.class_id for sc in ClassStudent.query.filter_by(student_id=student_id).all()]

        if not class_ids:
            return jsonify({'success': False, 'message': '无权评测此实验'})

        # 检查实验课程是否关联到学生所在班级
        course_classes = ClassCourse.query.filter_by(course_id=lab.course_id).all()
        accessible = any(cc.class_id in class_ids for cc in course_classes)

        if not accessible:
            return jsonify({'success': False, 'message': '无权评测此实验'})

        # 创建临时评测
        temp_dir = tempfile.mkdtemp()

        try:
            # 评测逻辑
            language = lab.language.lower()
            output = ""
            status = "System Error"
            score = 0

            if language in ['c']:
                code_file = os.path.join(temp_dir, 'main.c')
                with open(code_file, 'w', encoding='utf-8') as f:
                    f.write(code)

                # 编译C代码
                compile_cmd = ['gcc', '-o', os.path.join(temp_dir, 'main'), code_file]
                compile_result = subprocess.run(
                    compile_cmd,
                    capture_output=True,
                    text=True,
                    timeout=10
                )

                if compile_result.returncode != 0:
                    status = "Compile Error"
                    output = compile_result.stderr
                else:
                    # 运行程序
                    run_cmd = os.path.join(temp_dir, 'main')
                    try:
                        run_result = subprocess.run(
                            run_cmd,
                            capture_output=True,
                            text=True,
                            timeout=lab.time_limit / 1000
                        )

                        if run_result.returncode == 0:
                            status = "Accepted"
                            output = run_result.stdout
                            # 简单的评分逻辑
                            lines = run_result.stdout.strip().split('\n')
                            line_count = len(lines)
                            score = min(100, line_count * 10) if line_count > 0 else 60
                        else:
                            status = "Runtime Error"
                            output = run_result.stderr
                    except subprocess.TimeoutExpired:
                        status = "Time Limit Exceeded"
                        output = f"程序运行超过 {lab.time_limit}ms 时间限制"

            elif language in ['c++', 'cpp']:
                code_file = os.path.join(temp_dir, 'main.cpp')
                with open(code_file, 'w', encoding='utf-8') as f:
                    f.write(code)

                # 编译C++代码
                compile_cmd = ['g++', '-o', os.path.join(temp_dir, 'main'), code_file]
                compile_result = subprocess.run(
                    compile_cmd,
                    capture_output=True,
                    text=True,
                    timeout=10
                )

                if compile_result.returncode != 0:
                    status = "Compile Error"
                    output = compile_result.stderr
                else:
                    # 运行程序
                    run_cmd = os.path.join(temp_dir, 'main')
                    try:
                        run_result = subprocess.run(
                            run_cmd,
                            capture_output=True,
                            text=True,
                            timeout=lab.time_limit / 1000
                        )

                        if run_result.returncode == 0:
                            status = "Accepted"
                            output = run_result.stdout
                            lines = run_result.stdout.strip().split('\n')
                            line_count = len(lines)
                            score = min(100, line_count * 10) if line_count > 0 else 60
                        else:
                            status = "Runtime Error"
                            output = run_result.stderr
                    except subprocess.TimeoutExpired:
                        status = "Time Limit Exceeded"
                        output = f"程序运行超过 {lab.time_limit}ms 时间限制"

            elif language in ['python', 'py']:
                code_file = os.path.join(temp_dir, 'main.py')
                with open(code_file, 'w', encoding='utf-8') as f:
                    f.write(code)

                # 运行Python程序
                run_cmd = ['python', code_file]
                try:
                    run_result = subprocess.run(
                        run_cmd,
                        capture_output=True,
                        text=True,
                        timeout=lab.time_limit / 1000
                    )

                    if run_result.returncode == 0:
                        status = "Accepted"
                        output = run_result.stdout
                        lines = run_result.stdout.strip().split('\n')
                        line_count = len(lines)
                        score = min(100, line_count * 10) if line_count > 0 else 60
                    else:
                        status = "Runtime Error"
                        output = run_result.stderr
                except subprocess.TimeoutExpired:
                    status = "Time Limit Exceeded"
                    output = f"程序运行超过 {lab.time_limit}ms 时间限制"

            elif language in ['java']:
                code_file = os.path.join(temp_dir, 'Main.java')
                with open(code_file, 'w', encoding='utf-8') as f:
                    f.write(code)

                # 编译Java代码
                compile_cmd = ['javac', code_file]
                compile_result = subprocess.run(
                    compile_cmd,
                    capture_output=True,
                    text=True,
                    cwd=temp_dir,
                    timeout=10
                )

                if compile_result.returncode != 0:
                    status = "Compile Error"
                    output = compile_result.stderr
                else:
                    # 运行Java程序
                    run_cmd = ['java', '-cp', temp_dir, 'Main']
                    try:
                        run_result = subprocess.run(
                            run_cmd,
                            capture_output=True,
                            text=True,
                            timeout=lab.time_limit / 1000
                        )

                        if run_result.returncode == 0:
                            status = "Accepted"
                            output = run_result.stdout
                            lines = run_result.stdout.strip().split('\n')
                            line_count = len(lines)
                            score = min(100, line_count * 10) if line_count > 0 else 60
                        else:
                            status = "Runtime Error"
                            output = run_result.stderr
                    except subprocess.TimeoutExpired:
                        status = "Time Limit Exceeded"
                        output = f"程序运行超过 {lab.time_limit}ms 时间限制"
            else:
                status = "Compile Error"
                output = f"不支持的语言: {lab.language}"

            # 限制输出长度
            if len(output) > 5000:
                output = output[:5000] + "\n...（输出过长，已截断）"

            return jsonify({
                'success': True,
                'status': status,
                'output': output,
                'score': score,
                'language': lab.language
            })

        finally:
            # 清理临时目录
            try:
                shutil.rmtree(temp_dir)
            except:
                pass

    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'评测系统错误: {str(e)}'
        })


def judge_submission(submission_id):
    """评测实验提交"""
    submission = LabSubmission.query.get(submission_id)
    if not submission:
        return

    lab = Lab.query.get(submission.lab_id)
    if not lab:
        return

    try:
        # 1. 编译中
        submission.status = 1
        db.session.commit()

        # 2. 创建临时目录和文件
        temp_dir = tempfile.mkdtemp()
        code_file = None

        try:
            # 根据语言创建代码文件
            language = lab.language.lower()
            if language in ['c']:
                code_file = os.path.join(temp_dir, 'main.c')
                with open(code_file, 'w', encoding='utf-8') as f:
                    f.write(submission.code)

                # 编译C代码
                compile_cmd = ['gcc', '-o', os.path.join(temp_dir, 'main'), code_file]
                compile_result = subprocess.run(
                    compile_cmd,
                    capture_output=True,
                    text=True,
                    timeout=10
                )

                if compile_result.returncode != 0:
                    # 编译错误
                    submission.status = 3
                    submission.result_status = "Compile Error"
                    submission.compile_info = compile_result.stderr
                    submission.score = 0
                    db.session.commit()
                    return

                # 运行程序
                run_cmd = os.path.join(temp_dir, 'main')

            elif language in ['c++', 'cpp']:
                code_file = os.path.join(temp_dir, 'main.cpp')
                with open(code_file, 'w', encoding='utf-8') as f:
                    f.write(submission.code)

                # 编译C++代码
                compile_cmd = ['g++', '-o', os.path.join(temp_dir, 'main'), code_file]
                compile_result = subprocess.run(
                    compile_cmd,
                    capture_output=True,
                    text=True,
                    timeout=10
                )

                if compile_result.returncode != 0:
                    # 编译错误
                    submission.status = 3
                    submission.result_status = "Compile Error"
                    submission.compile_info = compile_result.stderr
                    submission.score = 0
                    db.session.commit()
                    return

                # 运行程序
                run_cmd = os.path.join(temp_dir, 'main')

            elif language in ['python', 'py']:
                code_file = os.path.join(temp_dir, 'main.py')
                with open(code_file, 'w', encoding='utf-8') as f:
                    f.write(submission.code)

                # Python不需要编译
                run_cmd = ['python', code_file]

            elif language in ['java']:
                # Java需要特殊处理，创建Main.java文件
                code_file = os.path.join(temp_dir, 'Main.java')
                with open(code_file, 'w', encoding='utf-8') as f:
                    f.write(submission.code)

                # 编译Java代码
                compile_cmd = ['javac', code_file]
                compile_result = subprocess.run(
                    compile_cmd,
                    capture_output=True,
                    text=True,
                    cwd=temp_dir,
                    timeout=10
                )

                if compile_result.returncode != 0:
                    # 编译错误
                    submission.status = 3
                    submission.result_status = "Compile Error"
                    submission.compile_info = compile_result.stderr
                    submission.score = 0
                    db.session.commit()
                    return

                # 运行Java程序
                run_cmd = ['java', '-cp', temp_dir, 'Main']

            else:
                # 不支持的语言
                submission.status = 3
                submission.result_status = "Compile Error"
                submission.compile_info = f"不支持的语言: {lab.language}"
                submission.score = 0
                db.session.commit()
                return

            # 3. 运行中
            submission.status = 2
            db.session.commit()

            try:
                # 运行程序，设置超时
                run_result = subprocess.run(
                    run_cmd,
                    capture_output=True,
                    text=True,
                    timeout=lab.time_limit / 1000,  # 转换为秒
                    shell=(language not in ['python', 'java'])  # 对于C/C++程序使用shell
                )

                # 4. 运行完成
                submission.status = 3

                if run_result.returncode == 0:
                    # 运行成功
                    submission.result_status = "Accepted"
                    submission.output_result = run_result.stdout[:5000]  # 限制输出长度

                    # 简单的评分逻辑：根据输出行数评分（这只是一个示例）
                    lines = run_result.stdout.strip().split('\n')
                    line_count = len(lines)
                    if line_count > 0:
                        submission.score = min(100, line_count * 10)
                    else:
                        submission.score = 60  # 默认分数
                else:
                    # 运行时错误
                    submission.result_status = "Runtime Error"
                    submission.output_result = run_result.stderr[:5000]
                    submission.score = 0

                submission.compile_info = "编译成功" if language not in ['python'] else "解释执行"

            except subprocess.TimeoutExpired:
                # 超时
                submission.status = 3
                submission.result_status = "Time Limit Exceeded"
                submission.output_result = f"程序运行超过 {lab.time_limit}ms 时间限制"
                submission.score = 0
                submission.compile_info = "编译成功" if language not in ['python'] else "解释执行"

            except Exception as e:
                # 其他错误
                submission.status = 3
                submission.result_status = "Runtime Error"
                submission.output_result = f"运行时错误: {str(e)}"
                submission.score = 0
                submission.compile_info = "编译成功" if language not in ['python'] else "解释执行"

        finally:
            # 清理临时目录
            try:
                shutil.rmtree(temp_dir)
            except:
                pass

        db.session.commit()

    except Exception as e:
        # 评测过程中发生错误
        submission.status = 3
        submission.result_status = "System Error"
        submission.compile_info = f"评测系统错误: {str(e)}"
        submission.score = 0
        db.session.commit()

# ==========================================
# 7. 实验管理模块（基于Lab表）
# ==========================================
UPLOAD_LAB_FOLDER = os.path.join(BASE_DIR, 'static', 'uploads', 'labs')
os.makedirs(UPLOAD_LAB_FOLDER, exist_ok=True)
app.config['UPLOAD_LAB_FOLDER'] = UPLOAD_LAB_FOLDER


@app.route('/labs')
def list_labs():
    """实验列表页"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    teacher_id = session['user_id']
    now = datetime.now()

    # 获取教师的所有课程
    courses = Course.query.filter_by(teacher_id=teacher_id).all()
    teacher_course_ids = [c.id for c in courses]

    # 查询实验
    query = Lab.query.filter(Lab.course_id.in_(teacher_course_ids))

    # 筛选条件
    course_id = request.args.get('course_id')
    lab_type = request.args.get('type')
    status_filter = request.args.get('status')

    if course_id and course_id.isdigit():
        query = query.filter(Lab.course_id == int(course_id))

    if lab_type:
        query = query.filter(Lab.lab_type == lab_type)

    # 按状态筛选
    if status_filter and status_filter.isdigit():
        status_filter = int(status_filter)
        if status_filter == 0:  # 未开始
            query = query.filter(Lab.deadline > now)
        elif status_filter == 1:  # 进行中
            query = query.filter(Lab.deadline >= now)
        elif status_filter == 2:  # 已截止
            query = query.filter(Lab.deadline < now)

    labs = query.order_by(Lab.deadline.desc()).all()

    # 计算每个实验的提交统计
    for lab in labs:
        lab.course = Course.query.get(lab.course_id)

        # 获取关联的班级信息
        if lab.class_id:
            lab.class_info = Class.query.get(lab.class_id)
        else:
            lab.class_info = None

        # 计算提交人数
        lab.submitted_count = LabSubmission.query.filter_by(lab_id=lab.id).count()

        # 计算总学生人数
        if lab.class_id:
            lab.total_students = ClassStudent.query.filter_by(class_id=lab.class_id).count()
        else:
            lab.total_students = 0

        # 判断状态
        if now <= lab.deadline:
            lab.status = 1  # 进行中
        else:
            lab.status = 2  # 已截止

    return render_template('labs/teacher_list.html',
                           labs=labs,
                           courses=courses,
                           lab_types=[ '设计', '基础', '综合'])


@app.route('/labs/create', methods=['GET', 'POST'])
def create_lab():
    """创建实验页"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    teacher_id = session['user_id']

    if request.method == 'POST':
        # 获取表单数据
        title = request.form.get('title')
        course_id = request.form.get('course_id')
        lab_type = request.form.get('type')
        requirements = request.form.get('requirements')
        steps = request.form.get('steps', '')
        template_code = request.form.get('template_code', '')
        language = request.form.get('language', 'python')
        time_limit = request.form.get('time_limit', 0)
        memory_limit = request.form.get('memory_limit', 0)
        deadline_str = request.form.get('deadline')
        class_ids = request.form.getlist('class_ids')  # 获取选中的班级

        # 验证必填字段
        if not all([title, course_id, lab_type, requirements, deadline_str]) or not class_ids:
            flash('请填写完整信息，并至少选择一个班级')
            return redirect(url_for('create_lab'))

        # 验证课程权限
        course = Course.query.get(course_id)
        if not course or int(course.teacher_id) != int(teacher_id):
            flash('无权操作此课程')
            return redirect(url_for('create_lab'))

        # 解析时间
        deadline = datetime.strptime(deadline_str.replace('T', ' '), '%Y-%m-%d %H:%M')

        # 处理附件
        attachment_url = None
        if 'attachment' in request.files:
            file = request.files['attachment']
            if file and file.filename:
                filename = secure_filename(file.filename)
                if filename:
                    # 添加时间戳防止重名
                    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                    filename = f"{timestamp}_{filename}"

                    save_path = os.path.join(
                        app.config['UPLOAD_LAB_FOLDER'],
                        filename
                    )

                    # 确保目录存在
                    os.makedirs(os.path.dirname(save_path), exist_ok=True)
                    file.save(save_path)

                    attachment_url = f"/static/uploads/labs/{filename}"

        # 为每个选中的班级创建实验（与作业相同的方法）
        for class_id in class_ids:
            lab = Lab(
                title=title,
                course_id=course_id,
                class_id=int(class_id),  # 为每个班级单独创建
                lab_type=lab_type,
                requirements=requirements,
                steps=steps,
                template_code=template_code,
                language=language,
                time_limit=int(time_limit) if time_limit else 0,
                memory_limit=int(memory_limit) if memory_limit else 0,
                attachment_url=attachment_url,
                deadline=deadline
            )
            db.session.add(lab)

        db.session.commit()


        return redirect(url_for('list_labs'))

    # GET请求：显示创建表单
    courses = Course.query.filter_by(teacher_id=teacher_id).all()
    return render_template('labs/teacher_create.html', courses=courses)


@app.route('/labs/<int:lab_id>')
def lab_detail(lab_id):
    """实验详情页"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    lab = Lab.query.get_or_404(lab_id)

    # 验证权限
    course = Course.query.get(lab.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        flash('无权查看此实验')
        return redirect(url_for('list_labs'))

    # 获取关联信息
    lab.course = course
    lab.class_info = Class.query.get(lab.class_id) if lab.class_id else None

    # 获取学生提交情况
    students = []
    if lab.class_id:
        class_students = ClassStudent.query.filter_by(class_id=lab.class_id).all()

        for cs in class_students:
            student = User.query.get(cs.student_id)
            if student and student.role == 'student':
                submission = LabSubmission.query.filter_by(
                    lab_id=lab_id,
                    student_id=student.id
                ).first()

                students.append({
                    'id': student.id,
                    'username': student.username,
                    'submission': submission
                })

    # 计算统计信息
    lab.submitted_count = LabSubmission.query.filter_by(lab_id=lab_id).count()
    lab.total_students = len(students)

    # 判断实验状态
    now = datetime.now()
    lab.status = 1 if now <= lab.deadline else 2

    return render_template('labs/teacher_detail.html',
                           lab=lab,
                           students=students,
                           total_students=lab.total_students)


@app.route('/labs/<int:lab_id>/grade/<int:student_id>', methods=['GET', 'POST'])
def grade_lab(lab_id, student_id):
    """批改实验"""
    if 'user_id' not in session:
        return redirect(url_for('login'))

    lab = Lab.query.get_or_404(lab_id)

    # 验证权限
    course = Course.query.get(lab.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        flash('无权批改此实验')
        return redirect(url_for('list_labs'))

    student = User.query.get_or_404(student_id)
    submission = LabSubmission.query.filter_by(
        lab_id=lab_id,
        student_id=student_id
    ).first()

    if request.method == 'POST':
        if not submission:
            flash('该学生尚未提交实验')
            return redirect(url_for('lab_detail', lab_id=lab_id))

        # 获取批改数据
        score = request.form.get('score')
        comment = request.form.get('comment', '')

        # 验证分数
        if not score or not score.isdigit():
            flash('请输入有效的分数')
            return redirect(request.url)

        score = int(score)
        if not 0 <= score <= 100:
            flash('分数必须在0-100之间')
            return redirect(request.url)

        # 更新提交记录
        submission.score = score
        submission.comment = comment
        db.session.commit()

        flash('批改结果已保存')
        return redirect(url_for('lab_detail', lab_id=lab_id))

    # GET请求：显示批改页面
    lab.course = course

    return render_template('labs/teacher_grade.html',
                           lab=lab,
                           student=student,
                           submission=submission)


@app.route('/labs/<int:lab_id>/delete', methods=['POST'])
def delete_lab(lab_id):
    """删除实验"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': '未登录'})

    lab = Lab.query.get_or_404(lab_id)

    # 验证权限
    course = Course.query.get(lab.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        return jsonify({'success': False, 'message': '无权删除'})

    try:
        # 删除关联的提交记录
        LabSubmission.query.filter_by(lab_id=lab_id).delete()

        # 删除实验
        db.session.delete(lab)
        db.session.commit()

        return jsonify({'success': True, 'message': '删除成功'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'删除失败: {str(e)}'})

@app.route('/api/students_by_course/<int:course_id>')
def api_students_by_course(course_id):
    """获取课程关联的学生"""
    if 'user_id' not in session:
        return jsonify({'success': False})

    course = Course.query.get(course_id)
    if not course or int(course.teacher_id) != int(session['user_id']):
        return jsonify({'success': False})

    # 获取课程关联的班级
    class_courses = ClassCourse.query.filter_by(course_id=course_id).all()

    students = []
    for cc in class_courses:
        class_students = ClassStudent.query.filter_by(class_id=cc.class_id).all()
        for cs in class_students:
            student = User.query.get(cs.student_id)
            if student and student.role == 'student':
                # 避免重复添加
                if not any(s['id'] == student.id for s in students):
                    class_info = Class.query.get(cc.class_id)
                    students.append({
                        'id': student.id,
                        'username': student.username,
                        'class_name': class_info.class_name if class_info else '未知班级',
                        'grade': class_info.grade if class_info else '',
                        'major': class_info.major if class_info else ''
                    })

    return jsonify({'success': True, 'data': students})


@app.route('/api/lab_stats/<int:lab_id>')
def api_lab_stats(lab_id):
    """获取实验统计信息"""
    if 'user_id' not in session:
        return jsonify({'success': False})

    lab = Lab.query.get(lab_id)
    if not lab:
        return jsonify({'success': False})

    course = Course.query.get(lab.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        return jsonify({'success': False})

    # 统计信息
    total_submissions = LabSubmission.query.filter_by(lab_id=lab_id).count()

    # 分数分布
    scores = db.session.query(LabSubmission.score).filter_by(lab_id=lab_id).all()

    score_distribution = {
        '0-59': len([s for s in scores if s[0] is not None and s[0] < 60]),
        '60-79': len([s for s in scores if s[0] is not None and 60 <= s[0] < 80]),
        '80-100': len([s for s in scores if s[0] is not None and s[0] >= 80])
    }

    return jsonify({
        'success': True,
        'data': {
            'total_submissions': total_submissions,
            'score_distribution': score_distribution
        }
    })


@app.route('/labs/<int:lab_id>/run_code', methods=['POST'])
def run_lab_code(lab_id):
    """运行实验代码（示例，需要根据实际情况调整）"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': '未登录'})

    lab = Lab.query.get_or_404(lab_id)

    # 验证权限
    course = Course.query.get(lab.course_id)
    if int(course.teacher_id) != int(session['user_id']):
        return jsonify({'success': False, 'message': '无权操作'})

    try:
        data = request.get_json()
        code = data.get('code', '')

        # 这里应该实现代码运行逻辑
        # 示例：只返回一个模拟结果
        import random
        success = random.choice([True, False])

        if success:
            return jsonify({
                'success': True,
                'compile_result': '编译成功',
                'run_output': '代码运行成功\n输出结果：Hello World\n运行时间：0.123s\n内存使用：1024KB',
                'score': random.randint(70, 100)
            })
        else:
            return jsonify({
                'success': False,
                'compile_result': '编译失败\n错误信息：SyntaxError: invalid syntax\n行号：5',
                'run_output': '',
                'score': 0
            })

    except Exception as e:
        return jsonify({'success': False, 'message': f'运行失败: {str(e)}'})




















from openai import OpenAI
DASHSCOPE_API_KEY = os.getenv("DASHSCOPE_API_KEY", "sk-a58330a540a84311960bcbe8112e80ed")
client = OpenAI(
    api_key=DASHSCOPE_API_KEY,
    base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
)


# ================= AI 助教功能路由 =================
# 添加这个辅助函数
def filter_emoji(text):
    """
    过滤掉所有非 BMP 字符（即 4 字节的 Emoji），
    只保留 MySQL utf8 (utf8mb3) 能存下的字符。
    """
    if not text:
        return text
    # 只保留 Unicode 编码在 0000-FFFF 范围内的字符
    return "".join(c for c in text if c <= '\uFFFF')

@app.route('/api/ai/chat_stream', methods=['POST'])
def ai_chat_stream():
    """流式对话接口（修复 DetachedInstanceError 版）"""
    if 'user_id' not in session:
        return jsonify({'error': 'Unauthorized'}), 401

    data = request.json
    session_id = data.get('session_id')
    user_content = data.get('content')

    # 验证
    ai_session = AISession.query.filter_by(id=session_id, student_id=session['user_id']).first()
    if not ai_session:
        return jsonify({'error': 'Invalid Session'}), 403

    # 获取作业上下文
    assignment = Assignment.query.get(ai_session.ref_id)
    system_prompt = f"""你是一名专业的课程助教。
当前学生正在进行作业：【{assignment.title}】
作业要求：{assignment.requirements[:800] if assignment.requirements else '无'}
请引导学生思考，**不要直接给出完整代码**。如果需要写代码，请提供伪代码或关键片段。回复不用太长。
**请注意：绝对不要使用 Emoji 表情符号（如😊、👋等），仅使用纯文本和代码。**"""

    # 1. 存用户消息并提交
    user_msg = AIMessage(session_id=session_id, sender_role='user', content=user_content)
    db.session.add(user_msg)
    db.session.commit()

    # 【关键修复步骤 A】：提前提取 ID，变成普通整数
    current_msg_id = user_msg.id

    # 【关键修复步骤 B】：提前查询历史记录，并转为普通字典列表
    # 不要把 SQLAlchemy 对象对象直接传进 generate()
    recent_history_objs = AIMessage.query.filter_by(session_id=session_id) \
        .order_by(AIMessage.created_at.desc()).limit(8).all()

    history_data = []
    for m in recent_history_objs:
        history_data.append({
            'id': m.id,
            'role': m.sender_role,
            'content': m.content
        })

    # 生成器函数
    def generate():
        # 构建消息链
        messages = [{"role": "system", "content": system_prompt}]

        # 使用刚才转换好的普通字典 list，而不是数据库对象
        for m_dict in reversed(history_data):
            # 这里对比的是普通整数，不会触发数据库操作
            if m_dict['id'] != current_msg_id:
                role = "user" if m_dict['role'] == 'user' else "assistant"
                messages.append({"role": role, "content": m_dict['content']})

        messages.append({"role": "user", "content": user_content})

        full_content = ""
        full_reasoning = ""  # 【新增】用于拼接思考过程

        try:
            completion = client.chat.completions.create(
                model="qwen-plus",  # 必须显式写 model=
                messages=messages,  # 必须显式写 messages=
                stream=True,  # 必须显式写 stream=
                # Qwen 特有参数，开启深度思考
                extra_body={"enable_thinking": True}
            )

            for chunk in completion:
                delta = chunk.choices[0].delta

                # 1. 收集思考过程 (Reasoning Content)
                if hasattr(delta, 'reasoning_content') and delta.reasoning_content:
                    full_reasoning += delta.reasoning_content
                    yield f"data: {json.dumps({'type': 'thinking', 'text': delta.reasoning_content})}\n\n"

                # 2. 收集正式回复 (Content)
                if hasattr(delta, 'content') and delta.content:
                    full_content += delta.content
                    yield f"data: {json.dumps({'type': 'content', 'text': delta.content})}\n\n"

            # 保存到数据库
            with app.app_context():
                # 【关键修改】使用 filter_emoji 过滤掉表情包，防止报错
                safe_content = filter_emoji(full_content)
                safe_reasoning = filter_emoji(full_reasoning)

                ai_msg = AIMessage(
                    session_id=session_id,
                    sender_role='ai',
                    content=safe_content,  # 存入过滤后的内容
                    reasoning_content=safe_reasoning  # 存入过滤后的思考
                )
                db.session.add(ai_msg)
                db.session.commit()

            yield f"data: {json.dumps({'type': 'done'})}\n\n"
        except Exception as e:
            print(f"AI Error Details: {e}")  # 打印详细错误方便调试
            yield f"data: {json.dumps({'type': 'error', 'text': str(e)})}\n\n"

    return Response(stream_with_context(generate()), mimetype='text/event-stream')


# ================= AI 助教相关路由 (更新版) =================

@app.route('/student/ai/history')
def student_ai_history():
    """侧边栏入口：AI 会话历史列表"""
    if 'user_id' not in session or session.get('role') != 'student':
        return redirect(url_for('login'))

    # 获取该学生所有的 AI 会话，按时间倒序
    sessions = AISession.query.filter_by(student_id=session['user_id']) \
        .order_by(AISession.created_at.desc()).all()

    # 补充关联的作业信息（用于前端显示）
    for s in sessions:
        if s.ref_type == 1:
            s.assignment = Assignment.query.get(s.ref_id)

    return render_template('ai/history_list.html', sessions=sessions)


@app.route('/student/ai/chat/<int:session_id>')
def student_ai_chat_detail(session_id):
    """侧边栏入口：点击某条历史，进入全屏聊天页"""
    if 'user_id' not in session: return redirect(url_for('login'))

    ai_session = AISession.query.get_or_404(session_id)
    if int(ai_session.student_id) != int(session['user_id']):
        flash('无权访问此会话')
        return redirect(url_for('student_ai_history'))

    assignment = Assignment.query.get(ai_session.ref_id)
    return render_template('ai/chat_detail.html', ai_session=ai_session, assignment=assignment)


@app.route('/api/ai/session/init', methods=['POST'])
def ai_session_init():
    """初始化/获取会话 (修复缩进和Legacy警告版)"""
    # 1. 登录检查
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': '未登录'}), 401

    try:
        data = request.json
        student_id = session['user_id']
        assignment_id = data.get('assignmentId')

        # 2. 查找已有会话
        ai_session = AISession.query.filter_by(
            student_id=student_id, ref_type=1, ref_id=assignment_id
        ).first()

        history = []

        if not ai_session:
            # 3. 如果没有会话，创建新的
            # 【修正】使用 db.session.get 替代 query.get 以消除警告
            assignment = db.session.get(Assignment, assignment_id)

            if not assignment:
                return jsonify({'success': False, 'message': '作业不存在'}), 404

            ai_session = AISession(
                student_id=student_id,
                ref_type=1,
                ref_id=assignment_id,
                session_title=f"{assignment.title}",
                created_at=datetime.now()
            )
            db.session.add(ai_session)
            db.session.commit()
        else:
            # 4. 如果有会话，加载历史
            msgs = AIMessage.query.filter_by(session_id=ai_session.id) \
                .order_by(AIMessage.created_at.asc()).all()

            for m in msgs:
                # 尝试获取 reasoning_content，防止数据库没字段报错
                reasoning = getattr(m, 'reasoning_content', None)

                history.append({
                    'sender_role': m.sender_role,
                    'content': m.content,
                    'reasoning': reasoning,
                    'time': m.created_at.strftime('%m-%d %H:%M')
                })

        # 5. 【关键】确保 return 在 if/else 外面，保证一定会被执行
        return jsonify({
            'success': True,
            'session_id': ai_session.id,
            'history': history
        })

    except Exception as e:
        print(f"Init Session Error: {e}")
        return jsonify({'success': False, 'message': str(e)}), 500


@app.route('/api/ai/session/clear', methods=['POST'])
def ai_session_clear():
    """功能：彻底删除当前会话（包括消息和会话本身）"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': '未登录'}), 401

    data = request.json
    session_id = data.get('session_id')

    # 查询会话（确保是当前用户的）
    ai_session = AISession.query.filter_by(id=session_id, student_id=session['user_id']).first()

    if ai_session:
        try:
            # 1. 删除该会话下的所有消息
            AIMessage.query.filter_by(session_id=session_id).delete()
            # 2. 【新增】删除会话本身
            db.session.delete(ai_session)

            db.session.commit()
            return jsonify({'success': True})
        except Exception as e:
            db.session.rollback()
            return jsonify({'success': False, 'message': str(e)}), 500

    return jsonify({'success': False, 'message': '会话不存在'})

@app.route('/api/ai/session/delete', methods=['POST'])
def ai_session_delete():
    """功能：删除整个会话 (在列表页使用)"""
    if 'user_id' not in session: return jsonify({'success': False}), 401
    data = request.json
    session_id = data.get('session_id')

    ai_session = AISession.query.filter_by(id=session_id, student_id=session['user_id']).first()
    if ai_session:
        # 先删消息
        AIMessage.query.filter_by(session_id=session_id).delete()
        # 再删会话
        db.session.delete(ai_session)
        db.session.commit()
        return jsonify({'success': True})
    return jsonify({'success': False})

# 临时脚本：更新现有用户的明文密码为哈希密码
def update_existing_passwords():
    with app.app_context():
        users = User.query.all()
        for user in users:
            # 检查是否是明文密码（简单判断：哈希密码长度通常>20，明文<20）
            if len(user.password) < 20:
                user.password = generate_password_hash(user.password)
        db.session.commit()
        print("所有明文密码已更新为哈希密码")

# 首次运行时执行（执行一次后注释掉）
# update_existing_passwords()

if __name__ == '__main__':
    app.run(debug=True, port=5000)