# main.py
import os
import json
import re
import unicodedata
import uuid
import sqlite3
from datetime import datetime, timedelta
from typing import Optional

from fastapi import FastAPI, HTTPException, Depends, Header
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel, Field
from jose import jwt, JWTError
from passlib.context import CryptContext
from dotenv import load_dotenv
from openai import OpenAI
import logging
import chromadb
from chromadb.config import Settings
from pptx import Presentation
from pptx.util import Inches, Pt

from graphics import pick_template

try:
    from curriculum.jiaojiao_edu import JIAOJIAO_CURRICULUM_FULL, get_units_for_grade_course, get_all_grades, get_courses_for_grade
except ImportError:
    JIAOJIAO_CURRICULUM_FULL = {}
    def get_units_for_grade_course(grade, course):
        return []
    def get_all_grades():
        return ['一年级','二年级','三年级','四年级','五年级','六年级','七年级','八年级','九年级']
    def get_courses_for_grade(grade):
        return ['数学','语文','英语','物理','化学']

load_dotenv()

# ============ 配置 ============
ZHIPU_API_KEY = os.getenv("ZHIPU_API_KEY", "")
ZHIPU_MODEL = os.getenv("ZHIPU_MODEL", "GLM-4-Flash")
JWT_SECRET = os.getenv("JWT_SECRET", "dev-secret-change-me-in-production")
JWT_ALG = "HS256"
JWT_EXPIRE_MINUTES = 60 * 24 * 7

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
PPT_DIR = os.path.join(DATA_DIR, "ppts")
CHROMA_DIR = os.path.join(DATA_DIR, "chroma_db")
DB_PATH = os.path.join(DATA_DIR, "app.db")
STATIC_DIR = os.path.join(BASE_DIR, "static")

os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(PPT_DIR, exist_ok=True)

if not ZHIPU_API_KEY:
    print("=" * 60)
    print("[警告] 未设置 ZHIPU_API_KEY 环境变量")
    print("        AI 出题 / 讲解 / 巩固接口将不可用")
    print("=" * 60)

client = OpenAI(api_key=ZHIPU_API_KEY, base_url="https://open.bigmodel.cn/api/paas/v4/")

app = FastAPI(title="AI 出题与错题巩固系统", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)

pwd = CryptContext(schemes=["pbkdf2_sha256"], deprecated="auto")

# ============ 判题：宽松匹配 ============
_TRUE_ANSWERS = {"对", "正确", "√", "✓", "t", "true", "yes", "是"}
_FALSE_ANSWERS = {"错", "错误", "×", "✗", "x", "f", "false", "no", "否"}

_NUM_UNIT_RE = re.compile(
    r"^([+-]?\d+(?:\.\d+)?)"
    r"(cm|mm|km|dm|m|kg|g|mg|ml|l|℃|°c|%|"
    r"厘米|毫米|分米|千米|公里|米|千克|公斤|克|毫克|升|毫升|"
    r"元|角|分|个|只|条|本|张|岁|人|天|小时|分钟|秒|度)?$",
    re.IGNORECASE,
)

_PREFIX_NOISE = re.compile(r"^(约|大约|约为|大概是|大概|近似|近)")
_SUFFIX_NOISE = re.compile(r"(左右|上下|前后)$")


def _normalize_answer(s) -> str:
    if s is None:
        return ""
    s = str(s)
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"\s+", "", s)
    return s.strip().lower()


def _strip_noise(s: str) -> str:
    s = _PREFIX_NOISE.sub("", s)
    s = _SUFFIX_NOISE.sub("", s)
    return s


def _extract_number(s: str):
    m = _NUM_UNIT_RE.match(s)
    if not m:
        return None
    try:
        return float(m.group(1))
    except ValueError:
        return None


def is_answer_correct(user_answer, correct_answer, q_type: str = "") -> bool:
    ua = _normalize_answer(user_answer)
    ca = _normalize_answer(correct_answer)
    if not ca:
        return False

    if q_type == "single_choice":
        u = re.sub(r"[^a-d]", "", ua)[:1]
        c = re.sub(r"[^a-d]", "", ca)[:1]
        return bool(u) and u == c

    if q_type == "true_false":
        u = "t" if ua in _TRUE_ANSWERS else ("f" if ua in _FALSE_ANSWERS else ua)
        c = "t" if ca in _TRUE_ANSWERS else ("f" if ca in _FALSE_ANSWERS else ca)
        return u == c

    if ua == ca:
        return True

    ua2 = _strip_noise(ua)
    ca2 = _strip_noise(ca)
    if ua2 == ca2:
        return True

    un = _extract_number(ua2)
    cn = _extract_number(ca2)
    if un is not None and cn is not None:
        return abs(un - cn) < 1e-6

    return False


# ============ SVG 清洗（防 XSS + 格式校验） ============
_SVG_RE = re.compile(r"<svg[\s\S]*?</svg>", re.IGNORECASE)

def _clean_svg(svg) -> str:
    if not isinstance(svg, str) or not svg.strip():
        return ""
    m = _SVG_RE.search(svg)
    if not m:
        return ""
    s = m.group(0)
    s = re.sub(r"<script[\s\S]*?</script>", "", s, flags=re.IGNORECASE)
    s = re.sub(r"<foreignObject[\s\S]*?</foreignObject>", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\son\w+\s*=\s*\"[^\"]*\"", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\son\w+\s*=\s*'[^']*'", "", s, flags=re.IGNORECASE)
    s = re.sub(r"javascript:", "", s, flags=re.IGNORECASE)
    return s

def _attach_figure(q: dict) -> dict:
    """为单道题补充 figure_svg（题干图），以及 option_svgs（选项图）"""
    # 1. 处理题干图
    svg = _clean_svg(q.get("figure_svg", ""))
    if not svg:
        text = str(q.get("content", "")) + " " + str(q.get("knowledge_point", ""))
        svg = pick_template(text)
    q["figure_svg"] = svg

    # 2. 处理选项图（针对纯文字单选选项自动匹配）
    q["option_svgs"] = []
    options = q.get("options", [])
    if isinstance(options, list) and options:
        for opt in options:
            # 去掉选项可能带的前缀，如 "A. 正方形" -> "正方形"
            opt_text = re.sub(r"^[A-D][\.、\s]*", "", str(opt)).strip()
            opt_svg = pick_template(opt_text)
            q["option_svgs"].append(opt_svg)

    return q


# ============ SQLite 初始化 ============
def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""CREATE TABLE IF NOT EXISTS users (
        id TEXT PRIMARY KEY, phone TEXT UNIQUE,
        password_hash TEXT, created_at TEXT
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS questions (
        id TEXT PRIMARY KEY, user_id TEXT, grade TEXT, course TEXT, unit TEXT,
        content TEXT, answer TEXT, explanation TEXT, created_at TEXT
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS wrong_questions (
        id TEXT PRIMARY KEY, user_id TEXT, question_id TEXT,
        question_content TEXT, correct_answer TEXT, user_answer TEXT,
        knowledge_point TEXT, explanation TEXT, created_at TEXT
    )""")
    cols = [r[1] for r in c.execute("PRAGMA table_info(users)").fetchall()]
    if "nickname" not in cols:
        c.execute("ALTER TABLE users ADD COLUMN nickname TEXT")
    if "avatar" not in cols:
        c.execute("ALTER TABLE users ADD COLUMN avatar TEXT")
    conn.commit()
    conn.close()

init_db()

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

# ============ ChromaDB 初始化 ============
collection = None
try:
    logging.getLogger("chromadb.telemetry.product.posthog").setLevel(logging.CRITICAL)
    _chroma = chromadb.PersistentClient(path=CHROMA_DIR, settings=Settings(anonymized_telemetry=False))
    collection = _chroma.get_or_create_collection(name="wrong_questions")
    print("[OK] ChromaDB 初始化成功")
except Exception as e:
    print(f"[警告] ChromaDB 初始化失败（{e}），举一反三将退化为按知识点匹配")

# ============ 认证 ============
def create_token(user_id: str, phone: str) -> str:
    payload = {
        "sub": user_id,
        "phone": phone,
        "exp": datetime.utcnow() + timedelta(minutes=JWT_EXPIRE_MINUTES),
    }
    return jwt.encode(payload, JWT_SECRET, algorithm=JWT_ALG)

def get_current_user(authorization: str = Header(...)):
    try:
        token = authorization.replace("Bearer ", "")
        payload = jwt.decode(token, JWT_SECRET, algorithms=[JWT_ALG])
        return {"user_id": payload["sub"], "phone": payload["phone"]}
    except JWTError:
        raise HTTPException(401, "登录已过期，请重新登录")

def _user_payload(row) -> dict:
    keys = row.keys()
    phone = row["phone"]
    nickname = row["nickname"] if "nickname" in keys else None
    avatar = row["avatar"] if "avatar" in keys else None
    return {
        "user_id": row["id"],
        "phone": phone,
        "nickname": nickname or f"学员{phone[-4:]}",
        "avatar": avatar or "🐼",
    }

# ============ 数据模型 ============
class RegisterReq(BaseModel):
    phone: str = Field(..., pattern=r"^1(3[0-9]|4[5-9]|5[0-35-9]|6[2567]|7[0-8]|8[0-9]|9[0-35-9])\d{8}$")
    password: str = Field(..., min_length=6)

class LoginReq(BaseModel):
    phone: str
    password: str

class DeleteAccountReq(BaseModel):
    password: str

class GenerateQuizReq(BaseModel):
    grade: str
    course: str
    unit: str
    count: int = 5
    difficulty: str = "easy"

class ExplainReq(BaseModel):
    question_content: str
    knowledge_point: Optional[str] = ""

class SubmitAnswerReq(BaseModel):
    question_id: str
    user_answer: str

class ConsolidateReq(BaseModel):
    limit: int = 5

# ============ 1. 注册 / 登录 / 当前用户 ============
@app.post("/register")
def register(req: RegisterReq):
    conn = get_db()
    cur = conn.cursor()
    if cur.execute("SELECT 1 FROM users WHERE phone=?", (req.phone,)).fetchone():
        conn.close()
        raise HTTPException(400, "该手机号已注册")
    user_id = str(uuid.uuid4())
    nickname = f"学员{req.phone[-4:]}"
    avatar = "🐼"
    cur.execute(
        "INSERT INTO users (id, phone, password_hash, created_at, nickname, avatar) VALUES (?,?,?,?,?,?)",
        (user_id, req.phone, pwd.hash(req.password), datetime.utcnow().isoformat(), nickname, avatar),
    )
    conn.commit()
    conn.close()
    return {"user_id": user_id, "token": create_token(user_id, req.phone), "phone": req.phone, "nickname": nickname, "avatar": avatar}

@app.post("/login")
def login(req: LoginReq):
    conn = get_db()
    row = conn.execute("SELECT * FROM users WHERE phone=?", (req.phone,)).fetchone()
    conn.close()
    if not row or not pwd.verify(req.password, row["password_hash"]):
        raise HTTPException(401, "手机号或密码错误")
    payload = _user_payload(row)
    return {"token": create_token(row["id"], req.phone), **payload}

@app.get("/me")
def me(user=Depends(get_current_user)):
    conn = get_db()
    row = conn.execute("SELECT * FROM users WHERE id=?", (user["user_id"],)).fetchone()
    conn.close()
    if not row:
        raise HTTPException(404, "用户不存在")
    return _user_payload(row)

# ============ 1.1 注销账号 ============
@app.post("/account/delete")
def delete_account(req: DeleteAccountReq, user=Depends(get_current_user)):
    conn = get_db()
    row = conn.execute("SELECT * FROM users WHERE id=?", (user["user_id"],)).fetchone()
    if not row:
        conn.close()
        raise HTTPException(404, "用户不存在")
    if not pwd.verify(req.password, row["password_hash"]):
        conn.close()
        raise HTTPException(400, "密码错误")

    if collection is not None:
        try: collection.delete(where={"user_id": user["user_id"]})
        except Exception as e: print(f"[警告] 向量删除失败: {e}")

    conn.execute("DELETE FROM wrong_questions WHERE user_id=?", (user["user_id"],))
    conn.execute("DELETE FROM questions WHERE user_id=?", (user["user_id"],))
    conn.execute("DELETE FROM users WHERE id=?", (user["user_id"],))
    conn.commit()
    conn.close()
    return {"message": "账号已注销"}

# ============ 2. 生成试题 ============
QUIZ_PROMPT = """你是一位资深{grade}{course}老师，请围绕单元"{unit}"生成{count}道{difficulty}难度的题目。
要求：
1. 题型混合：单选题、填空题、判断题。
2. 每题必须包含：题目内容、标准答案、详细解析、涉及的知识点标签。
3. 如果题目涉及图形，必须额外返回 figure_svg 字段，内容是一个完整、合法的 SVG 字符串；如果不涉及图形，figure_svg 返回空字符串 ""。
4. 必须输出严格合法的 JSON 数组，不要输出 JSON 以外的任何文字。
JSON 格式示例：
[{{"type":"single_choice","content":"题干","options":["正方形","正方体","三角形","圆"],"answer":"B","explanation":"解析","knowledge_point":"立体图形","figure_svg":""}}]
注意：单选题 answer 只填选项字母 A/B/C/D；判断题 answer 只填"对"或"错"。"""

@app.post("/generate_quiz")
def generate_quiz(req: GenerateQuizReq, user=Depends(get_current_user)):
    if not ZHIPU_API_KEY:
        raise HTTPException(500, "服务端未配置 ZHIPU_API_KEY")
    prompt = QUIZ_PROMPT.format(**req.model_dump())
    try:
        resp = client.chat.completions.create(
            model=ZHIPU_MODEL,
            messages=[{"role": "user", "content": prompt}],
            response_format={"type": "json_object"},
            temperature=0.7,
        )
        raw = resp.choices[0].message.content
        data = json.loads(raw)
        questions = data.get("questions", data) if isinstance(data, dict) else data
        if not isinstance(questions, list):
            raise ValueError("返回格式不是数组")
    except Exception as e:
        raise HTTPException(500, f"题目生成失败: {e}")

    conn = get_db()
    cur = conn.cursor()
    result = []
    for q in questions:
        if not isinstance(q, dict): continue
        q = _attach_figure(q) # 处理图形兜底
        qid = str(uuid.uuid4())
        cur.execute(
            "INSERT INTO questions VALUES (?,?,?,?,?,?,?,?,?)",
            (qid, user["user_id"], req.grade, req.course, req.unit, json.dumps(q, ensure_ascii=False),
             str(q.get("answer", "")), q.get("explanation", ""), datetime.utcnow().isoformat())
        )
        q["question_id"] = qid
        result.append(q)
    conn.commit()
    conn.close()
    return {"questions": result}

# ============ 3. 思路讲解 ============
EXPLAIN_PROMPT = """你是一位耐心的{grade}老师。学生这道题不会做：
题目：{question_content}
知识点：{knowledge_point}

请生成一份分步引导，输出严格 JSON：
{{"title":"讲解标题","hint":"一句话启发，不直接给出答案","steps":[{{"heading":"步骤标题","bullets":["要点1","要点2"]}}],"summary":"易错点总结"}}

要求：
- steps 共 4~6 个，按“读懂题意 → 找已知条件 → 列式/推理 → 得出结论 → 回头验证”的顺序拆解
- hint 只写一句话，只给思考方向，绝不能泄露最终答案
- summary 用 1~3 句话点出本题的易错点和自检方法
- 语言适合{grade}学生理解，避免超纲术语
- 只输出 JSON，不要输出 JSON 以外的任何文字"""

def _call_explain_ai(req: ExplainReq):
    if not ZHIPU_API_KEY:
        raise HTTPException(500, "服务端未配置 ZHIPU_API_KEY")
    prompt = EXPLAIN_PROMPT.format(grade="中小学生", knowledge_point=req.knowledge_point or "本题涉及知识点", question_content=req.question_content)
    try:
        resp = client.chat.completions.create(
            model=ZHIPU_MODEL, messages=[{"role": "user", "content": prompt}],
            response_format={"type": "json_object"}, temperature=0.5,
        )
        return json.loads(resp.choices[0].message.content)
    except Exception as e:
        raise HTTPException(500, f"讲解生成失败: {e}")

@app.post("/explain")
def explain(req: ExplainReq, user=Depends(get_current_user)):
    plan = _call_explain_ai(req)
    plan["knowledge_point"] = req.knowledge_point or ""
    return plan

@app.post("/explain_ppt")
def explain_ppt(req: ExplainReq, user=Depends(get_current_user)):
    plan = _call_explain_ai(req)
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[0])
    if cover.shapes.title is not None: cover.shapes.title.text = plan.get("title", "题目讲解")
    for ph in cover.placeholders:
        if ph.placeholder_format.idx == 1:
            ph.text = f"知识点：{req.knowledge_point}"
            break
    for s in plan.get("slides", []):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        if slide.shapes.title is not None: slide.shapes.title.text = s.get("heading", "")
        for ph in slide.placeholders:
            if ph.placeholder_format.idx == 1:
                tf = ph.text_frame
                tf.clear()
                for i, b in enumerate(s.get("bullets", [])):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    p.text = str(b)
                    p.font.size = Pt(20)
                break
    filename = f"explain_{uuid.uuid4().hex[:8]}.pptx"
    filepath = os.path.join(PPT_DIR, filename)
    prs.save(filepath)
    return FileResponse(filepath, filename=filename, media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation")

# ============ 4. 提交答案 + 错题入库 ============
@app.post("/submit_answer")
def submit_answer(req: SubmitAnswerReq, user=Depends(get_current_user)):
    conn = get_db()
    q = conn.execute("SELECT * FROM questions WHERE id=? AND user_id=?", (req.question_id, user["user_id"])).fetchone()
    if not q:
        conn.close()
        raise HTTPException(404, "题目不存在")

    q_json = json.loads(q["content"])
    correct_answer = str(q_json.get("answer", "")).strip()
    user_answer = req.user_answer.strip()
    correct = is_answer_correct(user_answer, correct_answer, q_json.get("type", ""))

    if not correct:
        wid = str(uuid.uuid4())
        conn.execute(
            "INSERT INTO wrong_questions VALUES (?,?,?,?,?,?,?,?,?)",
            (wid, user["user_id"], req.question_id, q["content"], correct_answer, user_answer,
             q_json.get("knowledge_point", ""), q_json.get("explanation", ""), datetime.utcnow().isoformat())
        )
        if collection is not None:
            doc = f"{q_json.get('content', '')} 知识点:{q_json.get('knowledge_point', '')} 解析:{q_json.get('explanation', '')}"
            try:
                collection.add(
                    documents=[doc], ids=[wid],
                    metadatas=[{"user_id": user["user_id"], "knowledge_point": q_json.get("knowledge_point", ""), "question_id": req.question_id}]
                )
            except Exception as e: print(f"[警告] 向量入库失败: {e}")
    conn.commit()
    conn.close()
    return {
        "correct": correct, "correct_answer": correct_answer,
        "explanation": q_json.get("explanation", ""),
        "knowledge_point": q_json.get("knowledge_point", ""),
        "figure_svg": _clean_svg(q_json.get("figure_svg", "")),
        "option_svgs": q_json.get("option_svgs", [])
    }

# ============ 5. 举一反三巩固 ============
CONSOLIDATE_PROMPT = """你是一位{grade}{course}老师。学生以下知识点掌握薄弱：
{weak_points}

请针对这些薄弱知识点，生成{count}道"举一反三"变式题。
要求：
1. 保留原知识点的核心考查目标，但改变题目情境、数字或提问角度。
2. 每道题必须包含：题干、答案、解析、知识点标签。
3. 如果题目涉及图形，必须额外返回 figure_svg 字段（完整合法的 SVG 字符串）。
4. 只输出 JSON 数组，不要任何额外文字。
格式：[{{"content":"题干","answer":"答案","explanation":"解析","knowledge_point":"知识点","figure_svg":""}}]"""

@app.post("/consolidate")
def consolidate(req: ConsolidateReq, user=Depends(get_current_user)):
    if not ZHIPU_API_KEY:
        raise HTTPException(500, "服务端未配置 ZHIPU_API_KEY")
    conn = get_db()
    wrong_rows = conn.execute("SELECT question_content, knowledge_point FROM wrong_questions WHERE user_id=? ORDER BY created_at DESC LIMIT 30", (user["user_id"],)).fetchall()
    conn.close()

    if not wrong_rows:
        return {"message": "暂无错题，无需巩固", "questions": [], "weak_points": []}

    weak_points = list({r["knowledge_point"] for r in wrong_rows if r["knowledge_point"]})
    weak_text = "、".join(weak_points[:8]) or "综合知识点"

    retrieved_docs = []
    if collection is not None:
        try:
            retrieved = collection.query(query_texts=[weak_text], n_results=min(5, len(wrong_rows)))
            if retrieved.get("documents"): retrieved_docs = retrieved["documents"][0]
        except Exception as e: print(f"[警告] 向量检索失败: {e}")

    prompt = CONSOLIDATE_PROMPT.format(grade="对应年级", course="对应课程", weak_points=weak_text, count=req.limit)
    if retrieved_docs: prompt += "\n\n参考母题：\n" + "\n---\n".join(retrieved_docs)
    else: prompt += "\n\n参考母题：\n" + "\n---\n".join(r["question_content"] for r in wrong_rows[:5])

    try:
        resp = client.chat.completions.create(
            model=ZHIPU_MODEL, messages=[{"role": "user", "content": prompt}],
            response_format={"type": "json_object"}, temperature=0.8,
        )
        raw = resp.choices[0].message.content
        data = json.loads(raw)
        qs = data.get("questions", data) if isinstance(data, dict) else data
    except Exception as e:
        raise HTTPException(500, f"巩固题生成失败: {e}")

    if isinstance(qs, list):
        qs = [_attach_figure(q) for q in qs if isinstance(q, dict)]

    return {"weak_points": weak_points, "questions": qs}

# ============ 静态文件托管 ============
@app.get("/")
def index():
    return FileResponse(os.path.join(STATIC_DIR, "index.html"))

@app.get("/health")
def health():
    return {"status": "ok", "zhipu_configured": bool(ZHIPU_API_KEY), "chromadb_ready": collection is not None}

@app.get("/curriculum/units")
def get_curriculum_units(grade: str, course: str):
    try: return {"units": get_units_for_grade_course(grade, course)}
    except Exception as e: raise HTTPException(500, f"获取单元列表失败: {e}")

@app.get("/curriculum/grades")
def get_curriculum_grades():
    try: return {"grades": get_all_grades()}
    except Exception as e: raise HTTPException(500, f"获取年级列表失败: {e}")

@app.get("/curriculum/courses")
def get_curriculum_courses(grade: str):
    try: return {"courses": get_courses_for_grade(grade)}
    except Exception as e: raise HTTPException(500, f"获取科目列表失败: {e}")