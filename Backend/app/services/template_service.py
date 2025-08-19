import os
import uuid
import shutil
import hashlib
from datetime import datetime, timedelta
from typing import List, Optional, Dict
from sqlalchemy.orm import Session
from pptx import Presentation
from PIL import Image
import io
import json

from ..models.database import Template, get_db
from ..models.powerpoint import TemplateInfo
from ..config import settings
from ..utils.helpers import generate_thumbnail, validate_powerpoint_file


class TemplateService:
    
    def __init__(self):
        self.templates_dir = settings.templates_dir
        self.thumbnails_dir = os.path.join(self.templates_dir, 'thumbnails')
        os.makedirs(self.thumbnails_dir, exist_ok=True)
    
    async def upload_template(self, file_content: bytes, filename: str, 
                            name: str, description: str = "", 
                            category: str = "general", tags: List[str] = None,
                            db: Session = None) -> TemplateInfo:
        """Upload a new template"""
        try:
            # Validate PowerPoint file
            if not await validate_powerpoint_file(file_content):
                raise Exception("Fichier PowerPoint invalide")
            
            # Generate unique ID
            template_id = str(uuid.uuid4())
            
            # Calculate file hash
            file_hash = hashlib.sha256(file_content).hexdigest()
            
            # Check for duplicate
            if db:
                existing = db.query(Template).filter(Template.file_path.contains(file_hash)).first()
                if existing and existing.is_active:
                    raise Exception("Ce template existe déjà")
            
            # Save file
            file_extension = os.path.splitext(filename)[1]
            stored_filename = f"{template_id}{file_extension}"
            file_path = os.path.join(self.templates_dir, stored_filename)
            
            with open(file_path, 'wb') as f:
                f.write(file_content)
            
            # Get slide count
            slide_count = await self._get_slide_count(file_path)
            
            # Generate thumbnail
            thumbnail_path = await self._generate_thumbnail(file_path, template_id)
            
            # Save to database
            template_record = None
            if db:
                template_record = Template(
                    id=template_id,
                    name=name,
                    description=description,
                    category=category,
                    tags=json.dumps(tags or []),
                    file_path=file_path,
                    thumbnail_path=thumbnail_path,
                    slide_count=slide_count,
                    file_size=len(file_content),
                    is_active=True,
                    is_system=False,
                    upload_by="user",
                    created_at=datetime.utcnow()
                )
                db.add(template_record)
                db.commit()
                db.refresh(template_record)
            
            return TemplateInfo(
                id=template_id,
                name=name,
                description=description,
                thumbnail_url=f"/api/templates/{template_id}/thumbnail" if thumbnail_path else None,
                slide_count=slide_count,
                category=category,
                tags=tags or [],
                created_at=datetime.utcnow(),
                is_active=True
            )
            
        except Exception as e:
            # Cleanup on error
            try:
                if 'file_path' in locals() and os.path.exists(file_path):
                    os.remove(file_path)
                if 'thumbnail_path' in locals() and thumbnail_path and os.path.exists(thumbnail_path):
                    os.remove(thumbnail_path)
            except:
                pass
            raise Exception(f"Erreur lors de l'upload du template: {str(e)}")
    
    async def get_templates(self, category: Optional[str] = None, 
                          tags: Optional[List[str]] = None,
                          db: Session = None) -> List[TemplateInfo]:
        """Get list of available templates"""
        try:
            templates = []
            
            if db:
                query = db.query(Template).filter(Template.is_active == True)
                
                if category:
                    query = query.filter(Template.category == category)
                
                db_templates = query.all()
                
                for template in db_templates:
                    # Filter by tags if specified
                    if tags:
                        template_tags = template.tag_list
                        if not any(tag in template_tags for tag in tags):
                            continue
                    
                    templates.append(TemplateInfo(
                        id=template.id,
                        name=template.name,
                        description=template.description,
                        thumbnail_url=f"/api/templates/{template.id}/thumbnail" if template.thumbnail_path else None,
                        slide_count=template.slide_count,
                        category=template.category,
                        tags=template.tag_list,
                        created_at=template.created_at,
                        is_active=template.is_active
                    ))
            else:
                # Fallback: scan filesystem
                templates = await self._scan_filesystem_templates(category, tags)
            
            return templates
            
        except Exception as e:
            raise Exception(f"Erreur lors de la récupération des templates: {str(e)}")
    
    async def get_template(self, template_id: str, db: Session = None) -> Optional[TemplateInfo]:
        """Get a specific template"""
        try:
            if db:
                template = db.query(Template).filter(
                    Template.id == template_id,
                    Template.is_active == True
                ).first()
                
                if template:
                    return TemplateInfo(
                        id=template.id,
                        name=template.name,
                        description=template.description,
                        thumbnail_url=f"/api/templates/{template.id}/thumbnail" if template.thumbnail_path else None,
                        slide_count=template.slide_count,
                        category=template.category,
                        tags=template.tag_list,
                        created_at=template.created_at,
                        is_active=template.is_active
                    )
            
            return None
            
        except Exception as e:
            raise Exception(f"Erreur lors de la récupération du template: {str(e)}")
    
    async def get_template_file_path(self, template_id: str, db: Session = None) -> Optional[str]:
        """Get template file path"""
        try:
            if db:
                template = db.query(Template).filter(
                    Template.id == template_id,
                    Template.is_active == True
                ).first()
                
                if template and os.path.exists(template.file_path):
                    return template.file_path
            
            return None
            
        except Exception:
            return None
    
    async def get_template_thumbnail(self, template_id: str, db: Session = None) -> Optional[bytes]:
        """Get template thumbnail"""
        try:
            if db:
                template = db.query(Template).filter(
                    Template.id == template_id,
                    Template.is_active == True
                ).first()
                
                if template and template.thumbnail_path and os.path.exists(template.thumbnail_path):
                    with open(template.thumbnail_path, 'rb') as f:
                        return f.read()
            
            return None
            
        except Exception:
            return None
    
    async def delete_template(self, template_id: str, db: Session = None) -> bool:
        """Delete a template (soft delete)"""
        try:
            if db:
                template = db.query(Template).filter(Template.id == template_id).first()
                
                if template:
                    # Soft delete
                    template.is_active = False
                    template.updated_at = datetime.utcnow()
                    db.commit()
                    
                    # Optionally delete files
                    try:
                        if os.path.exists(template.file_path):
                            os.remove(template.file_path)
                        if template.thumbnail_path and os.path.exists(template.thumbnail_path):
                            os.remove(template.thumbnail_path)
                    except:
                        pass
                    
                    return True
            
            return False
            
        except Exception:
            return False
    
    async def update_template(self, template_id: str, name: Optional[str] = None,
                            description: Optional[str] = None, category: Optional[str] = None,
                            tags: Optional[List[str]] = None, db: Session = None) -> Optional[TemplateInfo]:
        """Update template metadata"""
        try:
            if db:
                template = db.query(Template).filter(
                    Template.id == template_id,
                    Template.is_active == True
                ).first()
                
                if template:
                    if name is not None:
                        template.name = name
                    if description is not None:
                        template.description = description
                    if category is not None:
                        template.category = category
                    if tags is not None:
                        template.tags = json.dumps(tags)
                    
                    template.updated_at = datetime.utcnow()
                    db.commit()
                    db.refresh(template)
                    
                    return TemplateInfo(
                        id=template.id,
                        name=template.name,
                        description=template.description,
                        thumbnail_url=f"/api/templates/{template.id}/thumbnail" if template.thumbnail_path else None,
                        slide_count=template.slide_count,
                        category=template.category,
                        tags=template.tag_list,
                        created_at=template.created_at,
                        is_active=template.is_active
                    )
            
            return None
            
        except Exception as e:
            raise Exception(f"Erreur lors de la mise à jour du template: {str(e)}")
    
    async def get_categories(self, db: Session = None) -> List[str]:
        """Get list of template categories"""
        try:
            categories = []
            
            if db:
                result = db.query(Template.category).filter(Template.is_active == True).distinct().all()
                categories = [r[0] for r in result if r[0]]
            else:
                categories = ['general', 'business', 'education', 'creative', 'minimal']
            
            return sorted(categories)
            
        except Exception:
            return ['general', 'business', 'education', 'creative', 'minimal']
    
    async def get_popular_tags(self, db: Session = None) -> List[str]:
        """Get popular tags"""
        try:
            tags = []
            
            if db:
                templates = db.query(Template).filter(Template.is_active == True).all()
                tag_counts = {}
                
                for template in templates:
                    template_tags = template.tag_list
                    for tag in template_tags:
                        tag_counts[tag] = tag_counts.get(tag, 0) + 1
                
                # Sort by popularity
                popular_tags = sorted(tag_counts.items(), key=lambda x: x[1], reverse=True)
                tags = [tag for tag, count in popular_tags[:20]]  # Top 20
            
            return tags
            
        except Exception:
            return []
    
    async def search_templates(self, query: str, db: Session = None) -> List[TemplateInfo]:
        """Search templates by name, description, or tags"""
        try:
            templates = []
            
            if db:
                # Search in name and description
                db_templates = db.query(Template).filter(
                    Template.is_active == True,
                    (Template.name.contains(query)) |
                    (Template.description.contains(query)) |
                    (Template.tags.contains(query))
                ).all()
                
                for template in db_templates:
                    templates.append(TemplateInfo(
                        id=template.id,
                        name=template.name,
                        description=template.description,
                        thumbnail_url=f"/api/templates/{template.id}/thumbnail" if template.thumbnail_path else None,
                        slide_count=template.slide_count,
                        category=template.category,
                        tags=template.tag_list,
                        created_at=template.created_at,
                        is_active=template.is_active
                    ))
            
            return templates
            
        except Exception as e:
            raise Exception(f"Erreur lors de la recherche de templates: {str(e)}")
    
    async def _get_slide_count(self, file_path: str) -> int:
        """Get number of slides in template"""
        try:
            prs = Presentation(file_path)
            return len(prs.slides)
        except Exception:
            return 0
    
    async def _generate_thumbnail(self, file_path: str, template_id: str) -> Optional[str]:
        """Generate thumbnail for template"""
        try:
            # This would require additional libraries for PowerPoint to image conversion
            # For now, create a placeholder thumbnail
            thumbnail_filename = f"{template_id}_thumb.png"
            thumbnail_path = os.path.join(self.thumbnails_dir, thumbnail_filename)
            
            # Create a simple placeholder image
            placeholder = Image.new('RGB', (200, 150), color=(240, 240, 240))
            placeholder.save(thumbnail_path, 'PNG')
            
            return thumbnail_path
            
        except Exception:
            return None
    
    async def _scan_filesystem_templates(self, category: Optional[str] = None, 
                                       tags: Optional[List[str]] = None) -> List[TemplateInfo]:
        """Scan filesystem for templates (fallback method)"""
        templates = []
        
        try:
            for filename in os.listdir(self.templates_dir):
                if filename.endswith('.pptx') and not filename.startswith('.'):
                    file_path = os.path.join(self.templates_dir, filename)
                    template_id = os.path.splitext(filename)[0]
                    
                    # Get file stats
                    stat = os.stat(file_path)
                    slide_count = await self._get_slide_count(file_path)
                    
                    templates.append(TemplateInfo(
                        id=template_id,
                        name=filename.replace('.pptx', '').replace('_', ' ').title(),
                        description="Template PowerPoint",
                        thumbnail_url=None,
                        slide_count=slide_count,
                        category="general",
                        tags=[],
                        created_at=datetime.fromtimestamp(stat.st_ctime),
                        is_active=True
                    ))
        except Exception:
            pass
        
        return templates
    
    async def cleanup_unused_templates(self, db: Session = None, days_old: int = 30) -> int:
        """Clean up unused templates"""
        try:
            cleaned = 0
            cutoff_date = datetime.utcnow() - timedelta(days=days_old)
            
            if db:
                # Find old inactive templates
                old_templates = db.query(Template).filter(
                    Template.is_active == False,
                    Template.updated_at < cutoff_date
                ).all()
                
                for template in old_templates:
                    try:
                        # Delete files
                        if os.path.exists(template.file_path):
                            os.remove(template.file_path)
                        if template.thumbnail_path and os.path.exists(template.thumbnail_path):
                            os.remove(template.thumbnail_path)
                        
                        # Delete record
                        db.delete(template)
                        cleaned += 1
                    except:
                        continue
                
                db.commit()
            
            return cleaned
            
        except Exception:
            return 0
    
    async def validate_template_integrity(self, template_id: str, db: Session = None) -> bool:
        """Validate template file integrity"""
        try:
            if db:
                template = db.query(Template).filter(Template.id == template_id).first()
                
                if template and os.path.exists(template.file_path):
                    # Check file size
                    current_size = os.path.getsize(template.file_path)
                    if current_size != template.file_size:
                        return False
                    
                    # Try to open with python-pptx
                    try:
                        prs = Presentation(template.file_path)
                        return len(prs.slides) == template.slide_count
                    except:
                        return False
            
            return False
            
        except Exception:
            return False