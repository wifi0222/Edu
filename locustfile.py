from locust import HttpUser, task, between, tag, events
import random

# ================= 配置区域 =================
# 请根据你的数据库实际情况修改这些 ID
TEST_COURSE_ID = 1  # 存在的课程ID
TEST_CLASS_ID = 1  # 存在的班级ID
TEST_EXAM_ID = 1  # 存在的考试ID
TEST_ASSIGNMENT_ID = 1  # 存在的作业ID
TEST_LAB_ID = 3  # 存在的实验ID
TEST_TYPE_ID = 1  # 存在的题型ID

# 测试账号 (格式: ID/用户名, 密码)
ADMIN_CRED = {"user_id": "0", "password": "admin_password", "role": "admin"}
# 注意：app.py 中 admin 默认 id=0, 如果你改了请同步修改
# 建议在数据库新建一个专门用于压测的 teacher 和 student 账号
TEACHER_CRED = {"user_id": "2024001", "password": "123456", "role": "teacher"}
STUDENT_CRED = {"user_id": "1001", "password": "123456", "role": "student"}


# ===========================================

class BaseUser(HttpUser):
    """基础用户类，处理登录逻辑"""
    abstract = True
    wait_time = between(1, 3)  # 模拟用户在页面间的思考时间 1-3秒

    def login(self, creds):
        """执行登录"""
        response = self.client.post("/login", data={
            "user_id": creds["user_id"],
            "password": creds["password"],
            "role": creds["role"]
        })
        if "登录" in response.text or response.status_code == 200:
            pass  # 登录成功
        else:
            print(f"Login failed for {creds['role']}: {response.text[:50]}...")


# ===========================================
# 1. 用户管理模块 (管理员视角)
# ===========================================
class AdminUser(BaseUser):
    weight = 1  # 权重，决定生成的比例

    def on_start(self):
        self.login(ADMIN_CRED)

    @tag('user_manage')
    @task
    def test_user_list(self):
        """测试用户列表加载"""
        self.client.get("/admin/user-manage")
        self.client.get("/admin/user-manage?role=teacher")
        self.client.get("/admin/user-manage?role=student")
        self.client.get("/admin/user-manage?role=admin")
        self.client.get("/logout")



# ===========================================
# 2. 教师相关模块 (题库、课程、班级)
# ===========================================
class TeacherUser(BaseUser):
    weight = 3  # 模拟更多教师操作

    def on_start(self):
        self.login(TEACHER_CRED)

    # --- 课程部分 ---
    @tag('course')
    @task(3)
    def view_course_list(self):
        self.client.get("/courses")

    @tag('course')
    @task(1)
    def view_course_detail(self):
        self.client.get(f"/courses/{TEST_COURSE_ID}")

    # --- 班级部分 ---
    @tag('class')
    @task(3)
    def view_class_list(self):
        self.client.get("/classes")

    @tag('class')
    @task(1)
    def view_class_detail(self):
        self.client.get(f"/classes/{TEST_CLASS_ID}")

    # --- 题库部分 ---
    @tag('question')
    @task(2)
    def view_question_types(self):
        self.client.get(f"/course/{TEST_COURSE_ID}/types")

    @tag('question')
    @task(2)
    def view_questions(self):
        self.client.get(f"/type/{TEST_TYPE_ID}/questions")

    # --- 作业管理 (教师端) ---
    @tag('assignment')
    @task
    def view_teacher_assignments(self):
        self.client.get("/assignments")

    # --- 实验管理 (教师端) ---
    @tag('lab')
    @task
    def view_teacher_labs(self):
        self.client.get("/labs")

    # --- 考试管理 (教师端) ---
    @tag('exam')
    @task
    def view_teacher_exams(self):
        self.client.get("/exams")


# ===========================================
# 3. 学生相关模块 (考试、作业、实验)
# ===========================================
class StudentUser(BaseUser):
    weight = 6  # 模拟最多的学生操作

    def on_start(self):
        self.login(STUDENT_CRED)

    # --- 课程部分 (学生端) ---
    @tag('course')
    @task
    def view_student_courses(self):
        self.client.get("/student/courses")

    # --- 考试部分 ---
    @tag('exam')
    @task(3)
    def view_exam_list(self):
        self.client.get("/student/exams")

    @tag('exam')
    @task(1)
    def enter_exam_page(self):
        # 仅进入考试页面，不提交，避免污染数据
        self.client.get(f"/student/exam/run/{TEST_EXAM_ID}")

    # --- 作业部分 ---
    @tag('assignment')
    @task(3)
    def view_assignment_list(self):
        self.client.get("/student/assignments")

    @tag('assignment')
    @task(1)
    def view_assignment_detail(self):
        self.client.get(f"/student/assignments/{TEST_ASSIGNMENT_ID}")

    # --- 实验部分 ---
    @tag('lab')
    @task(3)
    def view_lab_list(self):
        self.client.get("/student/labs")

    @tag('lab')
    @task(1)
    def view_lab_detail(self):
        self.client.get(f"/student/labs/{TEST_LAB_ID}")