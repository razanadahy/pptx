import os
import re
import hashlib
import uuid
import tempfile
import mimetypes
from datetime import datetime, timedelta
from typing import Optional, Union, List, Dict
from pathlib import Path
from PIL import Image
import io

from ..config import settings


def create_safe_filename(filename: str) -> str:
    """Create a safe filename by removing/replacing dangerous characters"""
    # Remove or replace dangerous characters
    safe_filename = re.sub(r'[<>:"/\\|?*]', '_', filename)
    
    # Remove any non-printable characters
    safe_filename = ''.join(char for char in safe_filename if char.isprintable())
    
    # Limit length
    if len(safe_filename) > 200:
        name, ext = os.path.splitext(safe_filename)
        safe_filename = name[:200-len(ext)] + ext
    
    # Ensure it's not empty or just whitespace
    if not safe_filename.strip():
        safe_filename = "unnamed_file"
    
    return safe_filename.strip()


def get_file_extension(filename: str) -> str:
    """Get file extension in lowercase"""
    return os.path.splitext(filename)[1].lower()


def get_file_size(file_path: str) -> int:
    """Get file size in bytes"""
    try:
        return os.path.getsize(file_path) if os.path.exists(file_path) else 0
    except:
        return 0


def format_file_size(size_bytes: int) -> str:
    """Format file size in human readable format"""
    if size_bytes == 0:
        return "0B"
    
    size_names = ["B", "KB", "MB", "GB", "TB"]
    i = 0
    while size_bytes >= 1024 and i < len(size_names) - 1:
        size_bytes /= 1024
        i += 1
    
    return f"{size_bytes:.1f}{size_names[i]}"


def generate_unique_id() -> str:
    """Generate a unique ID"""
    return str(uuid.uuid4())


def calculate_file_hash(file_content: bytes, algorithm: str = "sha256") -> str:
    """Calculate file hash"""
    if algorithm == "md5":
        return hashlib.md5(file_content).hexdigest()
    elif algorithm == "sha1":
        return hashlib.sha1(file_content).hexdigest()
    else:  # default to sha256
        return hashlib.sha256(file_content).hexdigest()


def is_valid_image(file_content: bytes) -> bool:
    """Check if file content is a valid image"""
    try:
        Image.open(io.BytesIO(file_content))
        return True
    except:
        return False


def is_valid_powerpoint(file_content: bytes) -> bool:
    """Check if file content is a valid PowerPoint file"""
    try:
        # Check magic bytes for ZIP format (PowerPoint files are ZIP archives)
        zip_magic = b'PK\x03\x04'
        if not file_content.startswith(zip_magic):
            return False
        
        # Additional checks could be added here
        return True
    except:
        return False


async def validate_powerpoint_file(file_content: bytes) -> bool:
    """Validate PowerPoint file asynchronously"""
    try:
        # Basic validation
        if len(file_content) == 0:
            return False
        
        # Check magic bytes
        if not is_valid_powerpoint(file_content):
            return False
        
        # Try to create a temporary file and test with python-pptx
        with tempfile.NamedTemporaryFile(suffix='.pptx', delete=False) as tmp_file:
            tmp_file.write(file_content)
            tmp_file.flush()
            
            try:
                from pptx import Presentation
                prs = Presentation(tmp_file.name)
                # If we can read it and it has slides, it's likely valid
                return len(prs.slides) >= 0
            except:
                return False
            finally:
                try:
                    os.unlink(tmp_file.name)
                except:
                    pass
    except:
        return False


def validate_image_file(file_content: bytes) -> bool:
    """Validate image file"""
    return is_valid_image(file_content)


def resize_image(image_content: bytes, max_width: int = 1920, max_height: int = 1080, 
                quality: int = 85) -> bytes:
    """Resize image while maintaining aspect ratio"""
    try:
        image = Image.open(io.BytesIO(image_content))
        
        # Convert RGBA to RGB if needed
        if image.mode in ('RGBA', 'LA', 'P'):
            background = Image.new('RGB', image.size, (255, 255, 255))
            if image.mode == 'P':
                image = image.convert('RGBA')
            background.paste(image, mask=image.split()[-1] if image.mode in ('RGBA', 'LA') else None)
            image = background
        
        # Calculate new dimensions
        width, height = image.size
        if width > max_width or height > max_height:
            ratio = min(max_width / width, max_height / height)
            new_width = int(width * ratio)
            new_height = int(height * ratio)
            image = image.resize((new_width, new_height), Image.Resampling.LANCZOS)
        
        # Save to bytes
        output = io.BytesIO()
        image.save(output, format='JPEG', quality=quality, optimize=True)
        return output.getvalue()
        
    except Exception:
        return image_content  # Return original if resize fails


def generate_thumbnail(image_content: bytes, size: tuple = (200, 150)) -> bytes:
    """Generate thumbnail from image"""
    try:
        image = Image.open(io.BytesIO(image_content))
        
        # Convert to RGB if needed
        if image.mode in ('RGBA', 'LA', 'P'):
            background = Image.new('RGB', image.size, (255, 255, 255))
            if image.mode == 'P':
                image = image.convert('RGBA')
            background.paste(image, mask=image.split()[-1] if image.mode in ('RGBA', 'LA') else None)
            image = background
        
        # Create thumbnail
        image.thumbnail(size, Image.Resampling.LANCZOS)
        
        # Save to bytes
        output = io.BytesIO()
        image.save(output, format='PNG', optimize=True)
        return output.getvalue()
        
    except Exception:
        # Return a default thumbnail
        default_image = Image.new('RGB', size, (240, 240, 240))
        output = io.BytesIO()
        default_image.save(output, format='PNG')
        return output.getvalue()


def clean_text(text: str) -> str:
    """Clean and sanitize text input"""
    if not text:
        return ""
    
    # Remove control characters
    cleaned = ''.join(char for char in text if ord(char) >= 32 or char in '\n\r\t')
    
    # Limit length
    if len(cleaned) > 10000:
        cleaned = cleaned[:10000] + "..."
    
    return cleaned.strip()


def validate_color_values(r: int, g: int, b: int, alpha: float = 1.0) -> bool:
    """Validate color values"""
    return (
        0 <= r <= 255 and
        0 <= g <= 255 and
        0 <= b <= 255 and
        0.0 <= alpha <= 1.0
    )


def validate_position(x: float, y: float, width: float, height: float) -> bool:
    """Validate position and dimensions"""
    return (
        x >= 0 and y >= 0 and
        width > 0 and height > 0 and
        x + width <= 20 and  # Max slide width in inches
        y + height <= 15     # Max slide height in inches
    )


def sanitize_filename_for_web(filename: str) -> str:
    """Sanitize filename for web usage"""
    # Remove special characters and spaces
    sanitized = re.sub(r'[^\w\-_\.]', '_', filename)
    
    # Remove multiple underscores
    sanitized = re.sub(r'_+', '_', sanitized)
    
    # Remove leading/trailing underscores
    sanitized = sanitized.strip('_')
    
    # Ensure it's not empty
    if not sanitized:
        sanitized = "file"
    
    return sanitized


def convert_to_inches(value: float, unit: str = "px", dpi: float = 96.0) -> float:
    """Convert different units to inches"""
    if unit == "px":
        return value / dpi
    elif unit == "cm":
        return value / 2.54
    elif unit == "mm":
        return value / 25.4
    elif unit == "pt":
        return value / 72.0
    else:  # assume inches
        return value


def convert_from_inches(value: float, unit: str = "px", dpi: float = 96.0) -> float:
    """Convert inches to different units"""
    if unit == "px":
        return value * dpi
    elif unit == "cm":
        return value * 2.54
    elif unit == "mm":
        return value * 25.4
    elif unit == "pt":
        return value * 72.0
    else:  # assume inches
        return value


def validate_email(email: str) -> bool:
    """Validate email format"""
    pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return bool(re.match(pattern, email))


def generate_download_token(file_id: str, expires_minutes: int = 60) -> str:
    """Generate a secure download token"""
    import secrets
    import base64
    
    # Create token data
    token_data = f"{file_id}:{datetime.utcnow().timestamp()}:{expires_minutes}"
    
    # Add random salt
    salt = secrets.token_hex(16)
    
    # Create hash
    token_hash = hashlib.sha256(f"{token_data}:{salt}:{settings.secret_key}".encode()).hexdigest()
    
    # Combine and encode
    full_token = f"{token_data}:{salt}:{token_hash}"
    return base64.urlsafe_b64encode(full_token.encode()).decode()


def validate_download_token(token: str, file_id: str) -> bool:
    """Validate download token"""
    try:
        import base64
        
        # Decode token
        decoded = base64.urlsafe_b64decode(token.encode()).decode()
        parts = decoded.split(':')
        
        if len(parts) != 5:
            return False
        
        token_file_id, timestamp, expires_minutes, salt, token_hash = parts
        
        # Check file ID match
        if token_file_id != file_id:
            return False
        
        # Check expiration
        token_time = datetime.fromtimestamp(float(timestamp))
        expires_time = token_time + timedelta(minutes=int(expires_minutes))
        
        if datetime.utcnow() > expires_time:
            return False
        
        # Validate hash
        token_data = f"{token_file_id}:{timestamp}:{expires_minutes}"
        expected_hash = hashlib.sha256(f"{token_data}:{salt}:{settings.secret_key}".encode()).hexdigest()
        
        return token_hash == expected_hash
        
    except:
        return False


def create_directory_if_not_exists(directory_path: str):
    """Create directory if it doesn't exist"""
    Path(directory_path).mkdir(parents=True, exist_ok=True)


def is_file_too_old(file_path: str, max_age_hours: int = 72) -> bool:
    """Check if file is too old based on modification time"""
    try:
        if not os.path.exists(file_path):
            return True
        
        file_time = datetime.fromtimestamp(os.path.getmtime(file_path))
        age_limit = datetime.utcnow() - timedelta(hours=max_age_hours)
        
        return file_time < age_limit
    except:
        return True


def get_mime_type(filename: str) -> str:
    """Get MIME type from filename"""
    mime_type, _ = mimetypes.guess_type(filename)
    return mime_type or "application/octet-stream"


def extract_base64_data(data_url: str) -> tuple:
    """Extract base64 data and MIME type from data URL"""
    try:
        if not data_url.startswith('data:'):
            return None, None
        
        # Split data URL
        header, data = data_url.split(',', 1)
        
        # Extract MIME type
        mime_type = header.split(';')[0].split(':')[1]
        
        # Decode base64 data
        import base64
        decoded_data = base64.b64decode(data)
        
        return decoded_data, mime_type
        
    except:
        return None, None


def create_error_response(message: str, details: str = None, code: int = 500) -> Dict:
    """Create standardized error response"""
    return {
        "error": message,
        "details": details,
        "code": code,
        "timestamp": datetime.utcnow().isoformat()
    }


def log_operation(operation: str, details: Dict = None, level: str = "info"):
    """Log operation with structured data"""
    import logging
    
    logger = logging.getLogger(__name__)
    
    log_data = {
        "operation": operation,
        "timestamp": datetime.utcnow().isoformat(),
        "details": details or {}
    }
    
    if level == "error":
        logger.error(f"{operation}: {log_data}")
    elif level == "warning":
        logger.warning(f"{operation}: {log_data}")
    else:
        logger.info(f"{operation}: {log_data}")


def measure_execution_time(func):
    """Decorator to measure function execution time"""
    import time
    from functools import wraps
    
    @wraps(func)
    async def async_wrapper(*args, **kwargs):
        start_time = time.time()
        try:
            result = await func(*args, **kwargs)
            return result
        finally:
            execution_time = time.time() - start_time
            log_operation(
                f"Function {func.__name__} executed",
                {"execution_time_seconds": execution_time}
            )
    
    @wraps(func)
    def sync_wrapper(*args, **kwargs):
        start_time = time.time()
        try:
            result = func(*args, **kwargs)
            return result
        finally:
            execution_time = time.time() - start_time
            log_operation(
                f"Function {func.__name__} executed",
                {"execution_time_seconds": execution_time}
            )
    
    # Return appropriate wrapper based on function type
    import asyncio
    if asyncio.iscoroutinefunction(func):
        return async_wrapper
    else:
        return sync_wrapper