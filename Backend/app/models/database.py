from sqlalchemy import Column, Integer, String, DateTime, Text, Boolean, Float, LargeBinary
from sqlalchemy.ext.declarative import declarative_base
from sqlalchemy.orm import sessionmaker
from sqlalchemy import create_engine
from datetime import datetime, timedelta
import json

from ..config import settings

Base = declarative_base()


class PresentationHistory(Base):
    __tablename__ = "presentation_history"
    
    id = Column(String, primary_key=True, index=True)
    title = Column(String(255), nullable=False)
    author = Column(String(100), default="PowerPoint Generator")
    company = Column(String(100), default="")
    slide_count = Column(Integer, nullable=False)
    template_id = Column(String, nullable=True)
    theme = Column(String(50), default="office")
    file_path = Column(String(500), nullable=False)
    file_size = Column(Integer, nullable=False)
    preview_images = Column(Text, nullable=True)  # JSON array of image paths
    status = Column(String(20), default="completed")
    error_message = Column(Text, nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow)
    expires_at = Column(DateTime, nullable=True)
    is_deleted = Column(Boolean, default=False)
    
    def __repr__(self):
        return f"<PresentationHistory(id='{self.id}', title='{self.title}')>"
    
    @property
    def preview_urls(self) -> list:
        if self.preview_images:
            try:
                return json.loads(self.preview_images)
            except json.JSONDecodeError:
                return []
        return []
    
    @preview_urls.setter
    def preview_urls(self, urls: list):
        self.preview_images = json.dumps(urls) if urls else None


class Template(Base):
    __tablename__ = "templates"
    
    id = Column(String, primary_key=True, index=True)
    name = Column(String(255), nullable=False)
    description = Column(Text, default="")
    category = Column(String(50), default="general")
    tags = Column(Text, nullable=True)  # JSON array of tags
    file_path = Column(String(500), nullable=False)
    thumbnail_path = Column(String(500), nullable=True)
    slide_count = Column(Integer, nullable=False)
    file_size = Column(Integer, nullable=False)
    is_active = Column(Boolean, default=True)
    is_system = Column(Boolean, default=False)  # System templates vs user uploads
    upload_by = Column(String(100), default="system")
    created_at = Column(DateTime, default=datetime.utcnow)
    updated_at = Column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    
    def __repr__(self):
        return f"<Template(id='{self.id}', name='{self.name}')>"
    
    @property
    def tag_list(self) -> list:
        if self.tags:
            try:
                return json.loads(self.tags)
            except json.JSONDecodeError:
                return []
        return []
    
    @tag_list.setter
    def tag_list(self, tags: list):
        self.tags = json.dumps(tags) if tags else None


class FileUpload(Base):
    __tablename__ = "file_uploads"
    
    id = Column(String, primary_key=True, index=True)
    original_filename = Column(String(255), nullable=False)
    stored_filename = Column(String(255), nullable=False)
    file_path = Column(String(500), nullable=False)
    file_size = Column(Integer, nullable=False)
    mime_type = Column(String(100), nullable=False)
    file_hash = Column(String(64), nullable=False)  # SHA-256 hash
    upload_type = Column(String(20), nullable=False)  # 'image', 'template', 'powerpoint'
    is_processed = Column(Boolean, default=False)
    created_at = Column(DateTime, default=datetime.utcnow)
    expires_at = Column(DateTime, nullable=True)
    
    def __repr__(self):
        return f"<FileUpload(id='{self.id}', filename='{self.original_filename}')>"
    
    def is_expired(self) -> bool:
        if self.expires_at:
            return datetime.utcnow() > self.expires_at
        return False


class GenerationJob(Base):
    __tablename__ = "generation_jobs"
    
    id = Column(String, primary_key=True, index=True)
    job_type = Column(String(20), nullable=False)  # 'create', 'modify'
    status = Column(String(20), default="pending")  # 'pending', 'processing', 'completed', 'failed'
    request_data = Column(Text, nullable=False)  # JSON of the request
    result_file_id = Column(String, nullable=True)
    error_message = Column(Text, nullable=True)
    progress = Column(Float, default=0.0)  # 0.0 to 100.0
    started_at = Column(DateTime, nullable=True)
    completed_at = Column(DateTime, nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow)
    
    def __repr__(self):
        return f"<GenerationJob(id='{self.id}', status='{self.status}')>"
    
    @property
    def request_json(self) -> dict:
        try:
            return json.loads(self.request_data)
        except json.JSONDecodeError:
            return {}
    
    @request_json.setter
    def request_json(self, data: dict):
        self.request_data = json.dumps(data)


class ApiUsage(Base):
    __tablename__ = "api_usage"
    
    id = Column(Integer, primary_key=True, autoincrement=True)
    endpoint = Column(String(100), nullable=False)
    method = Column(String(10), nullable=False)
    user_ip = Column(String(45), nullable=True)  # Support IPv6
    user_agent = Column(String(500), nullable=True)
    request_size = Column(Integer, default=0)
    response_size = Column(Integer, default=0)
    response_time = Column(Float, nullable=False)  # in milliseconds
    status_code = Column(Integer, nullable=False)
    error_message = Column(Text, nullable=True)
    timestamp = Column(DateTime, default=datetime.utcnow)
    
    def __repr__(self):
        return f"<ApiUsage(endpoint='{self.endpoint}', status={self.status_code})>"


# Database engine and session setup
engine = create_engine(
    settings.database_url,
    echo=settings.debug,
    pool_pre_ping=True,
    pool_recycle=300
)

SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)


def get_db():
    """Dependency for FastAPI to get database session"""
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


def create_tables():
    """Create all database tables"""
    Base.metadata.create_all(bind=engine)


def drop_tables():
    """Drop all database tables"""
    Base.metadata.drop_all(bind=engine)


# Utility functions for common database operations
class DatabaseManager:
    
    @staticmethod
    def cleanup_expired_files():
        """Clean up expired files and database records"""
        db = SessionLocal()
        try:
            # Get expired presentations
            expired_presentations = db.query(PresentationHistory).filter(
                PresentationHistory.expires_at < datetime.utcnow(),
                PresentationHistory.is_deleted == False
            ).all()
            
            # Get expired uploads
            expired_uploads = db.query(FileUpload).filter(
                FileUpload.expires_at < datetime.utcnow()
            ).all()
            
            # Mark as deleted (soft delete)
            for presentation in expired_presentations:
                presentation.is_deleted = True
            
            # Delete upload records
            for upload in expired_uploads:
                db.delete(upload)
            
            db.commit()
            return len(expired_presentations), len(expired_uploads)
            
        except Exception as e:
            db.rollback()
            raise e
        finally:
            db.close()
    
    @staticmethod
    def get_usage_stats(hours: int = 24):
        """Get API usage statistics for the last N hours"""
        db = SessionLocal()
        try:
            since = datetime.utcnow() - timedelta(hours=hours)
            
            stats = db.query(ApiUsage).filter(
                ApiUsage.timestamp >= since
            ).all()
            
            return {
                "total_requests": len(stats),
                "successful_requests": len([s for s in stats if 200 <= s.status_code < 400]),
                "failed_requests": len([s for s in stats if s.status_code >= 400]),
                "avg_response_time": sum(s.response_time for s in stats) / len(stats) if stats else 0,
                "total_data_processed": sum(s.request_size + s.response_size for s in stats)
            }
            
        finally:
            db.close()
    
    @staticmethod
    def log_api_usage(endpoint: str, method: str, user_ip: str, user_agent: str,
                     request_size: int, response_size: int, response_time: float,
                     status_code: int, error_message: str = None):
        """Log API usage for monitoring"""
        db = SessionLocal()
        try:
            usage = ApiUsage(
                endpoint=endpoint,
                method=method,
                user_ip=user_ip,
                user_agent=user_agent,
                request_size=request_size,
                response_size=response_size,
                response_time=response_time,
                status_code=status_code,
                error_message=error_message
            )
            db.add(usage)
            db.commit()
        except Exception:
            db.rollback()
        finally:
            db.close()