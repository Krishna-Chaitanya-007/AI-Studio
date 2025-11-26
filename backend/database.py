from sqlalchemy import create_engine, Column, Integer, String, Text, ForeignKey
from sqlalchemy.orm import sessionmaker, relationship, declarative_base
import json

# 1. Connect to a file named "app.db"
SQLALCHEMY_DATABASE_URL = "sqlite:///./app.db"
engine = create_engine(SQLALCHEMY_DATABASE_URL, connect_args={"check_same_thread": False})

# 2. Create the Session (The tool we use to talk to the DB)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()

# --- 3. DEFINE YOUR TABLES ---

class Project(Base):
    __tablename__ = "projects"
    id = Column(String, primary_key=True, index=True)
    topic = Column(String)
    doc_type = Column(String)
    
    # A project has many sections
    sections = relationship("Section", back_populates="project", cascade="all, delete-orphan")

class Section(Base):
    __tablename__ = "sections"
    id = Column(String, primary_key=True, index=True)
    title = Column(String)
    content = Column(Text)
    likes = Column(Integer, default=0)
    dislikes = Column(Integer, default=0)
    
    # We store comments as a JSON string because it's faster for this assignment
    # e.g., '[{"text": "Nice!", "timestamp": "..."}]'
    comments_json = Column(Text, default="[]") 
    
    project_id = Column(String, ForeignKey("projects.id"))
    project = relationship("Project", back_populates="sections")

# 4. Create the file immediately
Base.metadata.create_all(bind=engine)

# 5. Helper to get a database connection
def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()