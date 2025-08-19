from typing import List, Optional, Union, Any, Dict
from pydantic import validator, ValidationError
import re
import os
from datetime import datetime

from ..models.enums import (
    AnimationType, AnimationDirection, AnimationTrigger,
    ShapeType, SlideLayout, TextAlignment, LineStyle,
    SlideTransition, FontFamily, ImageFormat
)
from ..config import settings


class PowerPointValidators:
    """Collection of validators for PowerPoint generation"""
    
    @staticmethod
    def validate_slide_count(slides: List[Any]) -> List[Any]:
        """Validate number of slides"""
        if len(slides) == 0:
            raise ValueError("Au moins une slide est requise")
        
        if len(slides) > settings.max_slides:
            raise ValueError(f"Nombre maximum de slides dépassé ({settings.max_slides})")
        
        return slides
    
    @staticmethod
    def validate_elements_per_slide(texts: List[Any], images: List[Any], 
                                  shapes: List[Any], lines: List[Any]) -> bool:
        """Validate number of elements per slide"""
        total_elements = len(texts) + len(images) + len(shapes) + len(lines)
        
        if total_elements > settings.max_elements_per_slide:
            raise ValueError(f"Trop d'éléments par slide (max: {settings.max_elements_per_slide})")
        
        return True
    
    @staticmethod
    def validate_text_content(content: str) -> str:
        """Validate text content"""
        if not content or not content.strip():
            raise ValueError("Le contenu du texte ne peut pas être vide")
        
        if len(content) > 10000:
            raise ValueError("Le contenu du texte ne peut pas dépasser 10000 caractères")
        
        # Check for control characters (except newlines, tabs)
        if any(ord(char) < 32 and char not in '\n\r\t' for char in content):
            raise ValueError("Le texte contient des caractères de contrôle non autorisés")
        
        return content.strip()
    
    @staticmethod
    def validate_position(x: float, y: float, width: float, height: float) -> bool:
        """Validate position and dimensions"""
        if x < 0 or y < 0:
            raise ValueError("Les coordonnées ne peuvent pas être négatives")
        
        if width <= 0 or height <= 0:
            raise ValueError("Les dimensions doivent être positives")
        
        if width > 20 or height > 15:
            raise ValueError("Les dimensions dépassent les limites de la slide")
        
        if x + width > 20 or y + height > 15:
            raise ValueError("L'élément dépasse les limites de la slide")
        
        return True
    
    @staticmethod
    def validate_color(r: int, g: int, b: int, alpha: float = 1.0) -> bool:
        """Validate color values"""
        if not (0 <= r <= 255 and 0 <= g <= 255 and 0 <= b <= 255):
            raise ValueError("Les valeurs RGB doivent être entre 0 et 255")
        
        if not (0.0 <= alpha <= 1.0):
            raise ValueError("La valeur alpha doit être entre 0.0 et 1.0")
        
        return True
    
    @staticmethod
    def validate_font_size(size: int) -> int:
        """Validate font size"""
        if not (8 <= size <= 72):
            raise ValueError("La taille de police doit être entre 8 et 72")
        
        return size
    
    @staticmethod
    def validate_font_name(name: str) -> str:
        """Validate font name"""
        if not name or not name.strip():
            raise ValueError("Le nom de la police ne peut pas être vide")
        
        # Check for dangerous characters
        dangerous_chars = ['<', '>', '"', "'", '&', '\x00']
        if any(char in name for char in dangerous_chars):
            raise ValueError("Le nom de la police contient des caractères non autorisés")
        
        return name.strip()
    
    @staticmethod
    def validate_animation_duration(duration: float) -> float:
        """Validate animation duration"""
        if not (0.1 <= duration <= 10.0):
            raise ValueError("La durée d'animation doit être entre 0.1 et 10.0 secondes")
        
        return duration
    
    @staticmethod
    def validate_animation_delay(delay: float) -> float:
        """Validate animation delay"""
        if not (0.0 <= delay <= 60.0):
            raise ValueError("Le délai d'animation doit être entre 0.0 et 60.0 secondes")
        
        return delay
    
    @staticmethod
    def validate_image_data(file_path: Optional[str] = None, 
                          base64_data: Optional[str] = None) -> bool:
        """Validate image data"""
        if not file_path and not base64_data:
            raise ValueError("Soit file_path soit base64_data doit être fourni")
        
        if file_path and base64_data:
            raise ValueError("Seul file_path ou base64_data peut être fourni, pas les deux")
        
        if file_path:
            if not os.path.exists(file_path):
                raise ValueError(f"Le fichier image n'existe pas: {file_path}")
            
            # Check file extension
            allowed_extensions = ['.jpg', '.jpeg', '.png', '.gif', '.bmp']
            ext = os.path.splitext(file_path)[1].lower()
            if ext not in allowed_extensions:
                raise ValueError(f"Extension d'image non supportée: {ext}")
        
        if base64_data:
            try:
                import base64
                base64.b64decode(base64_data)
            except Exception:
                raise ValueError("Données base64 invalides")
        
        return True
    
    @staticmethod
    def validate_line_coordinates(start_x: float, start_y: float, 
                                end_x: float, end_y: float) -> bool:
        """Validate line coordinates"""
        if start_x < 0 or start_y < 0 or end_x < 0 or end_y < 0:
            raise ValueError("Les coordonnées de ligne ne peuvent pas être négatives")
        
        if start_x > 20 or start_y > 15 or end_x > 20 or end_y > 15:
            raise ValueError("Les coordonnées de ligne dépassent les limites de la slide")
        
        if start_x == end_x and start_y == end_y:
            raise ValueError("La ligne doit avoir une longueur non nulle")
        
        return True
    
    @staticmethod
    def validate_line_width(width: float) -> float:
        """Validate line width"""
        if not (0.1 <= width <= 10.0):
            raise ValueError("L'épaisseur de ligne doit être entre 0.1 et 10.0")
        
        return width
    
    @staticmethod
    def validate_rotation(rotation: float) -> float:
        """Validate rotation angle"""
        if not (-360.0 <= rotation <= 360.0):
            raise ValueError("L'angle de rotation doit être entre -360 et 360 degrés")
        
        return rotation
    
    @staticmethod
    def validate_presentation_title(title: str) -> str:
        """Validate presentation title"""
        if not title or not title.strip():
            raise ValueError("Le titre de la présentation ne peut pas être vide")
        
        if len(title) > 255:
            raise ValueError("Le titre ne peut pas dépasser 255 caractères")
        
        # Check for dangerous characters
        dangerous_chars = ['<', '>', '"', '&', '\x00']
        if any(char in title for char in dangerous_chars):
            raise ValueError("Le titre contient des caractères non autorisés")
        
        return title.strip()
    
    @staticmethod
    def validate_file_size(size: int) -> int:
        """Validate file size"""
        if size <= 0:
            raise ValueError("La taille de fichier doit être positive")
        
        if size > settings.max_file_size:
            size_mb = settings.max_file_size // 1024 // 1024
            raise ValueError(f"Fichier trop volumineux (max: {size_mb}MB)")
        
        return size
    
    @staticmethod
    def validate_email(email: str) -> str:
        """Validate email format"""
        pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
        if not re.match(pattern, email):
            raise ValueError("Format d'email invalide")
        
        return email.lower()
    
    @staticmethod
    def validate_template_id(template_id: str) -> str:
        """Validate template ID format"""
        if not template_id:
            raise ValueError("L'ID du template ne peut pas être vide")
        
        # Check for UUID format
        uuid_pattern = r'^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$'
        if not re.match(uuid_pattern, template_id, re.IGNORECASE):
            raise ValueError("Format d'ID de template invalide")
        
        return template_id.lower()
    
    @staticmethod
    def validate_slide_order(slide_order: List[int], total_slides: int) -> List[int]:
        """Validate slide reorder"""
        if len(slide_order) != total_slides:
            raise ValueError("L'ordre des slides doit contenir tous les indices")
        
        expected_indices = set(range(total_slides))
        provided_indices = set(slide_order)
        
        if expected_indices != provided_indices:
            raise ValueError("Indices de slides invalides")
        
        return slide_order
    
    @staticmethod
    def validate_search_query(query: str) -> str:
        """Validate search query"""
        if not query or not query.strip():
            raise ValueError("La requête de recherche ne peut pas être vide")
        
        if len(query) > 100:
            raise ValueError("La requête de recherche est trop longue (max: 100 caractères)")
        
        # Remove special characters that could cause issues
        cleaned_query = re.sub(r'[<>"\'\x00]', '', query)
        
        return cleaned_query.strip()
    
    @staticmethod
    def validate_tags(tags: List[str]) -> List[str]:
        """Validate tags list"""
        if not tags:
            return []
        
        if len(tags) > 20:
            raise ValueError("Maximum 20 tags autorisés")
        
        validated_tags = []
        for tag in tags:
            if not tag or not tag.strip():
                continue
            
            tag = tag.strip().lower()
            
            if len(tag) > 50:
                raise ValueError("Un tag ne peut pas dépasser 50 caractères")
            
            # Check for valid characters
            if not re.match(r'^[a-zA-Z0-9\-_\s]+$', tag):
                raise ValueError(f"Tag invalide: {tag}")
            
            if tag not in validated_tags:  # Avoid duplicates
                validated_tags.append(tag)
        
        return validated_tags
    
    @staticmethod
    def validate_category(category: str) -> str:
        """Validate category"""
        if not category:
            return "general"
        
        category = category.strip().lower()
        
        valid_categories = [
            'general', 'business', 'education', 'creative', 'minimal',
            'modern', 'classic', 'professional', 'colorful'
        ]
        
        if category not in valid_categories:
            raise ValueError(f"Catégorie invalide. Catégories autorisées: {', '.join(valid_categories)}")
        
        return category
    
    @staticmethod
    def validate_pagination(limit: int, offset: int) -> tuple:
        """Validate pagination parameters"""
        if limit <= 0:
            raise ValueError("La limite doit être positive")
        
        if limit > 100:
            raise ValueError("La limite ne peut pas dépasser 100")
        
        if offset < 0:
            raise ValueError("Le décalage ne peut pas être négatif")
        
        return limit, offset
    
    @staticmethod
    def validate_enum_value(value: str, enum_class: type, field_name: str) -> str:
        """Validate enum value"""
        try:
            return enum_class(value)
        except ValueError:
            valid_values = [e.value for e in enum_class]
            raise ValueError(f"{field_name} invalide. Valeurs autorisées: {', '.join(valid_values)}")


class SecurityValidators:
    """Security-related validators"""
    
    @staticmethod
    def validate_filename(filename: str) -> str:
        """Validate filename for security"""
        if not filename:
            raise ValueError("Nom de fichier manquant")
        
        # Check for path traversal
        if '..' in filename or '/' in filename or '\\' in filename:
            raise ValueError("Nom de fichier dangereux détecté")
        
        # Check for dangerous extensions
        dangerous_extensions = [
            '.exe', '.bat', '.cmd', '.com', '.scr', '.vbs', '.js', '.jar',
            '.php', '.asp', '.jsp', '.py', '.rb', '.sh', '.ps1'
        ]
        
        ext = os.path.splitext(filename)[1].lower()
        if ext in dangerous_extensions:
            raise ValueError("Type de fichier dangereux non autorisé")
        
        return filename
    
    @staticmethod
    def validate_mime_type(mime_type: str, allowed_types: List[str]) -> str:
        """Validate MIME type"""
        if mime_type not in allowed_types:
            raise ValueError(f"Type de fichier non autorisé: {mime_type}")
        
        return mime_type
    
    @staticmethod
    def sanitize_html_input(text: str) -> str:
        """Sanitize HTML input"""
        if not text:
            return ""
        
        # Remove HTML tags
        text = re.sub(r'<[^>]+>', '', text)
        
        # Escape special characters
        text = text.replace('&', '&amp;')
        text = text.replace('<', '&lt;')
        text = text.replace('>', '&gt;')
        text = text.replace('"', '&quot;')
        text = text.replace("'", '&#39;')
        
        return text
    
    @staticmethod
    def validate_ip_address(ip: str) -> bool:
        """Validate IP address format"""
        import ipaddress
        
        try:
            ipaddress.ip_address(ip)
            return True
        except ValueError:
            return False
    
    @staticmethod
    def validate_rate_limit(request_count: int, time_window_minutes: int, 
                          max_requests: int) -> bool:
        """Validate rate limiting"""
        if request_count > max_requests:
            raise ValueError(f"Limite de taux dépassée: {max_requests} requêtes par {time_window_minutes} minutes")
        
        return True


class BusinessValidators:
    """Business logic validators"""
    
    @staticmethod
    def validate_expiration_date(expires_at: datetime) -> datetime:
        """Validate expiration date"""
        if expires_at < datetime.utcnow():
            raise ValueError("La date d'expiration ne peut pas être dans le passé")
        
        # Limit maximum expiration to 30 days
        max_expiration = datetime.utcnow() + timedelta(days=30)
        if expires_at > max_expiration:
            raise ValueError("La date d'expiration ne peut pas dépasser 30 jours")
        
        return expires_at
    
    @staticmethod
    def validate_storage_quota(current_size: int, new_size: int, quota: int) -> bool:
        """Validate storage quota"""
        if current_size + new_size > quota:
            raise ValueError("Quota de stockage dépassé")
        
        return True
    
    @staticmethod
    def validate_concurrent_operations(active_count: int, max_concurrent: int) -> bool:
        """Validate concurrent operations limit"""
        if active_count >= max_concurrent:
            raise ValueError("Limite d'opérations simultanées atteinte")
        
        return True