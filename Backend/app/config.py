from pydantic_settings import BaseSettings
from typing import List
import os


class Settings(BaseSettings):
    app_name: str = "PowerPoint Generator API"
    app_version: str = "1.0.0"
    debug: bool = True
    
    # File storage settings
    upload_dir: str = "storage/uploads"
    generated_dir: str = "storage/generated" 
    templates_dir: str = "storage/templates"
    
    # File size limits
    max_file_size: int = 50 * 1024 * 1024  # 50MB
    max_slides: int = 100
    max_elements_per_slide: int = 50
    
    # Allowed file types
    allowed_image_types: List[str] = ["image/jpeg", "image/png", "image/gif", "image/bmp"]
    allowed_pptx_types: List[str] = ["application/vnd.openxmlformats-officedocument.presentationml.presentation"]
    
    # Database settings
    database_url: str = "sqlite:///./powerpoint_generator.db"
    
    # Security settings
    secret_key: str = "your-secret-key-here"
    access_token_expire_minutes: int = 30
    
    # API rate limiting
    rate_limit_per_minute: int = 60
    
    # Cleanup settings
    cleanup_interval_hours: int = 24
    file_retention_hours: int = 72  # 3 days
    
    class Config:
        env_file = ".env"


# Create directories if they don't exist
def create_directories():
    settings = Settings()
    os.makedirs(settings.upload_dir, exist_ok=True)
    os.makedirs(settings.generated_dir, exist_ok=True)
    os.makedirs(settings.templates_dir, exist_ok=True)


# Global settings instance
settings = Settings()
create_directories()