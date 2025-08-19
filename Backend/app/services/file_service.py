import os
import uuid
import hashlib
import shutil
import aiofiles
from datetime import datetime, timedelta
from typing import Optional, List, BinaryIO
from sqlalchemy.orm import Session
from fastapi import UploadFile
import mimetypes

from ..models.database import FileUpload, PresentationHistory, get_db
from ..config import settings
from ..utils.helpers import get_file_size, create_safe_filename


class FileService:
    
    def __init__(self):
        self.upload_dir = settings.upload_dir
        self.generated_dir = settings.generated_dir
        self.max_file_size = settings.max_file_size
        self.allowed_image_types = settings.allowed_image_types
        self.allowed_pptx_types = settings.allowed_pptx_types
    
    async def upload_file(self, file: UploadFile, upload_type: str = "powerpoint", 
                         db: Session = None) -> FileUpload:
        """Upload a file and store it safely"""
        try:
            # Validate file
            await self._validate_upload(file, upload_type)
            
            # Generate unique ID
            file_id = str(uuid.uuid4())
            
            # Read file content
            content = await file.read()
            file_size = len(content)
            
            # Calculate hash
            file_hash = hashlib.sha256(content).hexdigest()
            
            # Check for duplicate
            if db:
                existing = db.query(FileUpload).filter(
                    FileUpload.file_hash == file_hash,
                    FileUpload.upload_type == upload_type
                ).first()
                
                if existing and not existing.is_expired():
                    # Return existing file
                    return existing
            
            # Create safe filename
            safe_filename = create_safe_filename(file.filename)
            file_extension = os.path.splitext(safe_filename)[1]
            stored_filename = f"{file_id}_{safe_filename}"
            
            # Determine storage path
            if upload_type == "image":
                storage_dir = os.path.join(self.upload_dir, "images")
            elif upload_type == "template":
                storage_dir = os.path.join(self.upload_dir, "templates")
            else:
                storage_dir = self.upload_dir
            
            os.makedirs(storage_dir, exist_ok=True)
            file_path = os.path.join(storage_dir, stored_filename)
            
            # Save file
            async with aiofiles.open(file_path, 'wb') as f:
                await f.write(content)
            
            # Get MIME type
            mime_type = file.content_type or mimetypes.guess_type(file.filename)[0] or "application/octet-stream"
            
            # Calculate expiration
            expires_at = datetime.utcnow() + timedelta(hours=settings.file_retention_hours)
            
            # Create database record
            file_record = None
            if db:
                file_record = FileUpload(
                    id=file_id,
                    original_filename=file.filename,
                    stored_filename=stored_filename,
                    file_path=file_path,
                    file_size=file_size,
                    mime_type=mime_type,
                    file_hash=file_hash,
                    upload_type=upload_type,
                    created_at=datetime.utcnow(),
                    expires_at=expires_at
                )
                db.add(file_record)
                db.commit()
                db.refresh(file_record)
            
            return file_record or FileUpload(
                id=file_id,
                original_filename=file.filename,
                stored_filename=stored_filename,
                file_path=file_path,
                file_size=file_size,
                mime_type=mime_type,
                file_hash=file_hash,
                upload_type=upload_type,
                created_at=datetime.utcnow(),
                expires_at=expires_at
            )
            
        except Exception as e:
            # Cleanup on error
            if 'file_path' in locals() and os.path.exists(file_path):
                try:
                    os.remove(file_path)
                except:
                    pass
            raise Exception(f"Erreur lors de l'upload du fichier: {str(e)}")
    
    async def get_file(self, file_id: str, db: Session = None) -> Optional[FileUpload]:
        """Get file record by ID"""
        try:
            if db:
                return db.query(FileUpload).filter(FileUpload.id == file_id).first()
            return None
        except Exception:
            return None
    
    async def get_file_content(self, file_id: str, db: Session = None) -> Optional[bytes]:
        """Get file content by ID"""
        try:
            file_record = await self.get_file(file_id, db)
            if file_record and os.path.exists(file_record.file_path):
                async with aiofiles.open(file_record.file_path, 'rb') as f:
                    return await f.read()
            return None
        except Exception:
            return None
    
    async def delete_file(self, file_id: str, db: Session = None) -> bool:
        """Delete a file"""
        try:
            file_record = await self.get_file(file_id, db)
            if file_record:
                # Delete physical file
                if os.path.exists(file_record.file_path):
                    os.remove(file_record.file_path)
                
                # Delete database record
                if db:
                    db.delete(file_record)
                    db.commit()
                
                return True
            return False
        except Exception:
            return False
    
    async def save_generated_file(self, content: bytes, filename: str, 
                                presentation_title: str, slide_count: int,
                                template_id: Optional[str] = None,
                                file_id: Optional[str] = None,
                                db: Session = None) -> PresentationHistory:
        """Save a generated PowerPoint file"""
        try:
            # Use provided file_id or generate new one
            if not file_id:
                file_id = str(uuid.uuid4())
            
            # Create safe filename
            safe_filename = create_safe_filename(filename)
            if not safe_filename.endswith('.pptx'):
                safe_filename += '.pptx'
            
            stored_filename = f"{file_id}_{safe_filename}"
            file_path = os.path.join(self.generated_dir, stored_filename)
            
            # Save file
            async with aiofiles.open(file_path, 'wb') as f:
                await f.write(content)
            
            file_size = len(content)
            
            # Calculate expiration
            expires_at = datetime.utcnow() + timedelta(hours=settings.file_retention_hours)
            
            # Create database record
            history_record = None
            if db:
                history_record = PresentationHistory(
                    id=file_id,
                    title=presentation_title,
                    slide_count=slide_count,
                    template_id=template_id,
                    file_path=file_path,
                    file_size=file_size,
                    status="completed",
                    created_at=datetime.utcnow(),
                    expires_at=expires_at
                )
                db.add(history_record)
                db.commit()
                db.refresh(history_record)
            
            return history_record or PresentationHistory(
                id=file_id,
                title=presentation_title,
                slide_count=slide_count,
                template_id=template_id,
                file_path=file_path,
                file_size=file_size,
                status="completed",
                created_at=datetime.utcnow(),
                expires_at=expires_at
            )
            
        except Exception as e:
            # Cleanup on error
            if 'file_path' in locals() and os.path.exists(file_path):
                try:
                    os.remove(file_path)
                except:
                    pass
            raise Exception(f"Erreur lors de la sauvegarde du fichier généré: {str(e)}")
    
    async def get_presentation_history(self, limit: int = 50, 
                                     db: Session = None) -> List[PresentationHistory]:
        """Get presentation generation history"""
        try:
            if db:
                return db.query(PresentationHistory).filter(
                    PresentationHistory.is_deleted == False
                ).order_by(
                    PresentationHistory.created_at.desc()
                ).limit(limit).all()
            return []
        except Exception:
            return []
    
    async def get_presentation(self, file_id: str, 
                             db: Session = None) -> Optional[PresentationHistory]:
        """Get presentation by ID"""
        try:
            if db:
                return db.query(PresentationHistory).filter(
                    PresentationHistory.id == file_id,
                    PresentationHistory.is_deleted == False
                ).first()
            return None
        except Exception:
            return None
    
    async def get_presentation_content(self, file_id: str, 
                                     db: Session = None) -> Optional[bytes]:
        """Get presentation file content"""
        try:
            presentation = await self.get_presentation(file_id, db)
            if presentation and os.path.exists(presentation.file_path):
                async with aiofiles.open(presentation.file_path, 'rb') as f:
                    return await f.read()
            return None
        except Exception:
            return None
    
    async def cleanup_expired_files(self, db: Session = None) -> tuple:
        """Clean up expired files"""
        try:
            deleted_files = 0
            deleted_presentations = 0
            
            if db:
                # Clean up expired uploads
                expired_uploads = db.query(FileUpload).filter(
                    FileUpload.expires_at < datetime.utcnow()
                ).all()
                
                for upload in expired_uploads:
                    try:
                        if os.path.exists(upload.file_path):
                            os.remove(upload.file_path)
                        db.delete(upload)
                        deleted_files += 1
                    except:
                        continue
                
                # Clean up expired presentations (soft delete)
                expired_presentations = db.query(PresentationHistory).filter(
                    PresentationHistory.expires_at < datetime.utcnow(),
                    PresentationHistory.is_deleted == False
                ).all()
                
                for presentation in expired_presentations:
                    try:
                        if os.path.exists(presentation.file_path):
                            os.remove(presentation.file_path)
                        presentation.is_deleted = True
                        deleted_presentations += 1
                    except:
                        continue
                
                db.commit()
            
            return deleted_files, deleted_presentations
            
        except Exception as e:
            if db:
                db.rollback()
            return 0, 0
    
    async def get_storage_stats(self, db: Session = None) -> dict:
        """Get storage statistics"""
        try:
            stats = {
                "total_files": 0,
                "total_presentations": 0,
                "total_size_bytes": 0,
                "upload_dir_size": 0,
                "generated_dir_size": 0,
                "expired_files": 0
            }
            
            if db:
                # Count active uploads
                active_uploads = db.query(FileUpload).filter(
                    FileUpload.expires_at > datetime.utcnow()
                ).all()
                stats["total_files"] = len(active_uploads)
                
                # Count active presentations
                active_presentations = db.query(PresentationHistory).filter(
                    PresentationHistory.is_deleted == False
                ).all()
                stats["total_presentations"] = len(active_presentations)
                
                # Calculate sizes
                for upload in active_uploads:
                    stats["total_size_bytes"] += upload.file_size
                
                for presentation in active_presentations:
                    stats["total_size_bytes"] += presentation.file_size
                
                # Count expired files
                expired_count = db.query(FileUpload).filter(
                    FileUpload.expires_at < datetime.utcnow()
                ).count()
                stats["expired_files"] = expired_count
            
            # Calculate directory sizes
            stats["upload_dir_size"] = await self._get_directory_size(self.upload_dir)
            stats["generated_dir_size"] = await self._get_directory_size(self.generated_dir)
            
            return stats
            
        except Exception:
            return {
                "total_files": 0,
                "total_presentations": 0,
                "total_size_bytes": 0,
                "upload_dir_size": 0,
                "generated_dir_size": 0,
                "expired_files": 0
            }
    
    async def _validate_upload(self, file: UploadFile, upload_type: str):
        """Validate uploaded file"""
        # Check file size
        content = await file.read()
        file_size = len(content)
        await file.seek(0)  # Reset file pointer
        
        if file_size > self.max_file_size:
            raise Exception(f"Fichier trop volumineux (max: {self.max_file_size // 1024 // 1024}MB)")
        
        if file_size == 0:
            raise Exception("Fichier vide")
        
        # Check MIME type
        mime_type = file.content_type or mimetypes.guess_type(file.filename)[0]
        
        if upload_type == "image":
            if mime_type not in self.allowed_image_types:
                raise Exception(f"Type d'image non autorisé. Types acceptés: {', '.join(self.allowed_image_types)}")
        elif upload_type == "powerpoint":
            if mime_type not in self.allowed_pptx_types:
                raise Exception(f"Type de fichier non autorisé. Seuls les fichiers PowerPoint sont acceptés")
        
        # Check filename
        if not file.filename or file.filename.strip() == "":
            raise Exception("Nom de fichier manquant")
        
        # Check for dangerous file extensions
        dangerous_extensions = ['.exe', '.bat', '.cmd', '.com', '.scr', '.vbs', '.js']
        file_extension = os.path.splitext(file.filename.lower())[1]
        if file_extension in dangerous_extensions:
            raise Exception("Type de fichier dangereux non autorisé")
    
    async def _get_directory_size(self, directory: str) -> int:
        """Calculate total size of directory"""
        try:
            total_size = 0
            for dirpath, dirnames, filenames in os.walk(directory):
                for filename in filenames:
                    filepath = os.path.join(dirpath, filename)
                    if os.path.exists(filepath):
                        total_size += os.path.getsize(filepath)
            return total_size
        except Exception:
            return 0
    
    async def move_file(self, source_path: str, destination_path: str) -> bool:
        """Move a file from source to destination"""
        try:
            if os.path.exists(source_path):
                # Create destination directory if it doesn't exist
                os.makedirs(os.path.dirname(destination_path), exist_ok=True)
                shutil.move(source_path, destination_path)
                return True
            return False
        except Exception:
            return False
    
    async def copy_file(self, source_path: str, destination_path: str) -> bool:
        """Copy a file from source to destination"""
        try:
            if os.path.exists(source_path):
                # Create destination directory if it doesn't exist
                os.makedirs(os.path.dirname(destination_path), exist_ok=True)
                shutil.copy2(source_path, destination_path)
                return True
            return False
        except Exception:
            return False
    
    async def ensure_directories(self):
        """Ensure all required directories exist"""
        directories = [
            self.upload_dir,
            self.generated_dir,
            os.path.join(self.upload_dir, "images"),
            os.path.join(self.upload_dir, "templates")
        ]
        
        for directory in directories:
            os.makedirs(directory, exist_ok=True)
    
    async def get_file_info(self, file_path: str) -> Optional[dict]:
        """Get file information"""
        try:
            if os.path.exists(file_path):
                stat = os.stat(file_path)
                return {
                    "size": stat.st_size,
                    "created": datetime.fromtimestamp(stat.st_ctime),
                    "modified": datetime.fromtimestamp(stat.st_mtime),
                    "mime_type": mimetypes.guess_type(file_path)[0]
                }
            return None
        except Exception:
            return None