import google.generativeai as genai
from fastapi import FastAPI, HTTPException, Depends, status
from fastapi.security import OAuth2PasswordBearer, OAuth2PasswordRequestForm
from pydantic import BaseModel
from fastapi.middleware.cors import CORSMiddleware
from sqlalchemy import create_engine, Column, Integer, String, Text, ForeignKey
from sqlalchemy.orm import sessionmaker, relationship, declarative_base, Session
from fastapi.responses import FileResponse
from docx import Document
from pptx import Presentation
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Pt
from passlib.context import CryptContext
from jose import JWTError, jwt
import json, uuid, datetime, os, tempfile, re
from dotenv import load_dotenv

# --- CONFIG ---
load_dotenv()

API_KEY = os.getenv("API_KEY")
SECRET_KEY = os.getenv("SECRET_KEY")
ALGORITHM = os.getenv("ALGORITHM")

if not API_KEY:
    print("❌ CRITICAL: API_KEY is missing from .env")

genai.configure(api_key=API_KEY)

MODEL_NAME = "gemini-2.5-flash"
print(f"🚀 CONFIGURING MODEL: {MODEL_NAME}")

model = genai.GenerativeModel(MODEL_NAME)

app = FastAPI()
pwd_context = CryptContext(schemes=["bcrypt"], deprecated="auto")
oauth2_scheme = OAuth2PasswordBearer(tokenUrl="token")

app.add_middleware(
    CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"],
)

# --- DATABASE ---
SQLALCHEMY_DATABASE_URL = "sqlite:///./app.db"
engine = create_engine(SQLALCHEMY_DATABASE_URL, connect_args={"check_same_thread": False})
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()

class User(Base):
    __tablename__ = "users"
    id = Column(String, primary_key=True, index=True)
    username = Column(String, unique=True, index=True)
    hashed_password = Column(String)
    projects = relationship("Project", back_populates="owner")

class Project(Base):
    __tablename__ = "projects"
    id = Column(String, primary_key=True, index=True)
    topic = Column(String)
    doc_type = Column(String)
    owner_id = Column(String, ForeignKey("users.id"))
    owner = relationship("User", back_populates="projects")
    sections = relationship("Section", back_populates="project", cascade="all, delete-orphan")

class Section(Base):
    __tablename__ = "sections"
    id = Column(String, primary_key=True, index=True)
    title = Column(String)
    content = Column(Text)
    likes = Column(Integer, default=0)
    dislikes = Column(Integer, default=0)
    comments_json = Column(Text, default="[]") 
    history_json = Column(Text, default="[]")
    order_index = Column(Integer, default=0)
    project_id = Column(String, ForeignKey("projects.id"))
    project = relationship("Project", back_populates="sections")

Base.metadata.create_all(bind=engine)

def get_db():
    db = SessionLocal(); 
    try: yield db; 
    finally: db.close()

# --- AUTH ---
def get_password_hash(p): return pwd_context.hash(p)
def verify_password(p, h): return pwd_context.verify(p, h)
def create_access_token(d): return jwt.encode(d.copy(), SECRET_KEY, algorithm=ALGORITHM)

async def get_current_user(token: str = Depends(oauth2_scheme), db: Session = Depends(get_db)):
    try:
        payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        if not payload.get("sub"): raise HTTPException(401)
    except: raise HTTPException(401)
    user = db.query(User).filter(User.username == payload.get("sub")).first()
    if not user: raise HTTPException(401)
    return user

# --- MODELS ---
class UserAuth(BaseModel): username: str; password: str
class OutlineRequest(BaseModel): topic: str; doc_type: str; section_count: int
class ContentGenerationRequest(BaseModel): project_id: str; topic: str; doc_type: str; headings: list[str]
class SingleSectionRequest(BaseModel): project_id: str; topic: str; doc_type: str; section_title: str; order_index: int; all_headings: list[str]
class CommentRequest(BaseModel): text: str
class ExportRequest(BaseModel): topic: str; sections: list
class UpdateProjectRequest(BaseModel): topic: str; doc_type: str
class ReorderRequest(BaseModel): section_ids: list[str]
class RefineRequest(BaseModel): current_content: str; instruction: str
class ClearProjectRequest(BaseModel): project_id: str

# --- ROUTES ---
@app.post("/register")
def register(u: UserAuth, db: Session = Depends(get_db)):
    if db.query(User).filter(User.username == u.username).first(): raise HTTPException(400, "Taken")
    db.add(User(id=str(uuid.uuid4()), username=u.username, hashed_password=get_password_hash(u.password)))
    db.commit()
    return {"msg": "Created"}

@app.post("/token")
def login(form_data: OAuth2PasswordRequestForm = Depends(), db: Session = Depends(get_db)):
    user = db.query(User).filter(User.username == form_data.username).first()
    if not user or not verify_password(form_data.password, user.hashed_password): raise HTTPException(400)
    return {"access_token": create_access_token({"sub": user.username}), "token_type": "bearer"}

# --- PROJECT LOGIC ---
@app.get("/projects")
def get_projects(db: Session = Depends(get_db), u: User = Depends(get_current_user)):
    return db.query(Project).filter(Project.owner_id == u.id).all()

@app.get("/project/{pid}")
def get_project(pid: str, db: Session = Depends(get_db), u: User = Depends(get_current_user)):
    p = db.query(Project).filter(Project.id == pid, Project.owner_id == u.id).first()
    if not p: raise HTTPException(404)
    sections = sorted(p.sections, key=lambda s: s.order_index)
    return {
        "id": p.id, "topic": p.topic, "doc_type": p.doc_type,
        "sections": [{
            "id": s.id, "title": s.title, "content": s.content,
            "likes": s.likes, "dislikes": s.dislikes,
            "comments": json.loads(s.comments_json) if s.comments_json else [],
            "history": json.loads(s.history_json) if s.history_json else []
        } for s in sections]
    }

@app.put("/project/{pid}")
def update_project(pid: str, req: UpdateProjectRequest, db: Session = Depends(get_db), u: User = Depends(get_current_user)):
    p = db.query(Project).filter(Project.id == pid, Project.owner_id == u.id).first()
    if p: p.topic = req.topic; p.doc_type = req.doc_type; db.commit()
    return {"ok": True}

@app.delete("/project/{pid}")
def delete_project(pid: str, db: Session = Depends(get_db), u: User = Depends(get_current_user)):
    p = db.query(Project).filter(Project.id == pid, Project.owner_id == u.id).first()
    if p: db.delete(p); db.commit()
    return {"ok": True}

@app.post("/project/clear-sections")
def clear_sections(req: ClearProjectRequest, db: Session = Depends(get_db)):
    db.query(Section).filter(Section.project_id == req.project_id).delete(); db.commit()
    return {"ok": True}

# --- AI GENERATION ---
def clean_ai_text(text: str) -> str:
    if not text: return ""
    text = re.sub(r"^(Here is|Sure|Certainly|Below is).*?:\s*", "", text, flags=re.IGNORECASE).strip()
    text = text.replace("**", "")
    text = text.replace("* ", "• ").replace("- ", "• ")
    text = re.sub(r"^(\d+)\s*\n", r"\1. ", text, flags=re.MULTILINE)
    return text.strip()

@app.post("/generate-outline")
def gen_outline(req: OutlineRequest, u: User = Depends(get_current_user)):
    print(f"📝 OUTLINE REQUEST: {req.topic} using {MODEL_NAME}")
    prompt = f"Act as JSON API. Topic: {req.topic}. Type: {req.doc_type}. Count: {req.section_count}. Return ONLY JSON array of strings for titles."
    try:
        r = model.generate_content(prompt)
        print(f"✅ OUTLINE SUCCESS: {r.text}") 
        m = re.search(r"\[.*\]", r.text.strip(), re.DOTALL)
        if m: return {"titles": json.loads(m.group())}
        return {"titles": [l for l in r.text.split('\n') if l][:req.section_count]}
    except Exception as e:
        print(f"❌ OUTLINE CRASHED: {e}")
        # FALLBACK: If AI fails, we return generic titles so the UI doesn't freeze
        return {"titles": [f"Section {i+1} (Fallback)" for i in range(req.section_count)]}

@app.post("/generate-single-section")
def gen_single(req: SingleSectionRequest, db: Session = Depends(get_db), u: User = Depends(get_current_user)):
    print(f"⚙️ GENERATING SECTION: '{req.section_title}'")
    
    # Ensure Project Exists
    proj = db.query(Project).filter(Project.id == req.project_id).first()
    if not proj:
        proj = Project(id=req.project_id, topic=req.topic, doc_type=req.doc_type, owner_id=u.id)
        db.add(proj)
        db.commit()

    prompt = f"""Write content for section "{req.section_title}" of {req.doc_type} "{req.topic}".
    Context: {req.all_headings}. 
    
    STRICT RULES:
    1. Use bullet points (•) for lists. 
    2. Do NOT use Markdown bold (**). 
    3. Write about 150 words.
    4. Start directly with the content. Do NOT say "Here is the content" or "Sure".
    """
    
    try:
        r = model.generate_content(prompt)
        content = clean_ai_text(r.text.strip())
        print(f"✅ SECTION SUCCESS: {content[:30]}...")
    except Exception as e: 
        print(f"❌ SECTION CRASHED: {e}")
        # CRITICAL DEBUG: Puts the actual error in the text box
        content = f"⚠️ SYSTEM ERROR: {str(e)}"

    sid = str(uuid.uuid4())
    new_section = Section(
        id=sid, 
        title=req.section_title, 
        content=content, 
        project_id=req.project_id, 
        order_index=req.order_index
    )
    db.add(new_section)
    db.commit()
    
    return {
        "id": sid, 
        "title": req.section_title, 
        "content": content, 
        "likes": 0, 
        "dislikes": 0, 
        "comments": [], 
        "history": []
    }

# --- ACTIONS ---
@app.post("/project/{pid}/reorder")
def reorder(pid: str, req: ReorderRequest, db: Session = Depends(get_db)):
    for i, sid in enumerate(req.section_ids):
        s = db.query(Section).filter(Section.id == sid).first()
        if s: s.order_index = i
    db.commit()
    return {"ok": True}

@app.delete("/section/{sid}")
def del_sec(sid: str, db: Session = Depends(get_db)):
    db.query(Section).filter(Section.id == sid).delete(); db.commit(); return {"ok": True}

@app.post("/section/{sid}/refine")
def refine(sid: str, req: RefineRequest, db: Session = Depends(get_db)):
    s = db.query(Section).filter(Section.id == sid).first()
    if not s: raise HTTPException(404)
    
    h = json.loads(s.history_json) if s.history_json else []
    h.append({"content": s.content, "instruction": req.instruction, "timestamp": str(datetime.datetime.now())})
    s.history_json = json.dumps(h)
    
    try:
        prompt = f"""
    Original Text: {s.content}
    Instruction: {req.instruction}
    
    STRICT RULES:
    1. Rewrite the text based on the instruction.
    2. Do NOT use Markdown bold (**).
    3. Do NOT use Markdown headers (##).
    4. Maintain bullet points (•) if present.
    5. Return ONLY the updated content. No conversational filler.
    """
        r = model.generate_content(prompt)
        s.content = clean_ai_text(r.text.strip())
    except Exception as e:
        s.content = f"⚠️ REFINE ERROR: {str(e)}"
        
    db.commit()
    return {"content": s.content, "history": h}

@app.post("/section/{sid}/like")
def like(sid: str, db: Session = Depends(get_db)):
    s = db.query(Section).filter(Section.id == sid).first(); s.likes += 1; db.commit(); return {"likes": s.likes}
@app.post("/section/{sid}/dislike")
def dislike(sid: str, db: Session = Depends(get_db)):
    s = db.query(Section).filter(Section.id == sid).first(); s.dislikes += 1; db.commit(); return {"dislikes": s.dislikes}
@app.post("/section/{sid}/comment")
def comment(sid: str, req: CommentRequest, db: Session = Depends(get_db)):
    s = db.query(Section).filter(Section.id == sid).first()
    c = json.loads(s.comments_json) if s.comments_json else []
    c.append({"text": req.text, "timestamp": str(datetime.datetime.now())})
    s.comments_json = json.dumps(c); db.commit(); return {"comments": c}

# --- EXPORT ---
@app.post("/export/docx")
def export_d(req: ExportRequest):
    doc = Document(); doc.add_heading(req.topic, 0)
    for s in req.sections:
        doc.add_heading(s['title'], 1)
        for line in s['content'].split('\n'):
            if line.strip(): doc.add_paragraph(line.strip())
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx"); doc.save(tmp.name)
    return FileResponse(tmp.name, filename=f"{req.topic}.docx")

@app.post("/export/pptx")
def export_p(req: ExportRequest):
    prs = Presentation()
    for s in req.sections:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = s['title']
        tf = slide.placeholders[1].text_frame
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        tf.word_wrap = True 
        
        raw = s['content']
        if "•" in raw: items = raw.split('•')
        elif "\n" in raw: items = raw.split('\n')
        else: items = raw.split('. ')
        
        tf.clear()
        for item in items:
            clean = item.strip().strip('.').strip()
            if clean:
                p = tf.add_paragraph()
                p.text = clean
                p.level = 0
                p.font.size = Pt(18)
                p.space_after = Pt(10)

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx"); prs.save(tmp.name)
    return FileResponse(tmp.name, filename=f"{req.topic}.pptx")