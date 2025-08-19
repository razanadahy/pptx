import pytest
import tempfile
import os
import shutil
from fastapi.testclient import TestClient
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from sqlalchemy.pool import StaticPool

from app.main import app
from app.models.database import Base, get_db
from app.config import settings


# Test database URL - use in-memory SQLite
SQLALCHEMY_DATABASE_URL = "sqlite:///./test.db"

# Create test engine
engine = create_engine(
    SQLALCHEMY_DATABASE_URL,
    connect_args={"check_same_thread": False},
    poolclass=StaticPool,
)

TestingSessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)


def override_get_db():
    """Override database dependency for testing"""
    try:
        db = TestingSessionLocal()
        yield db
    finally:
        db.close()


@pytest.fixture(scope="session")
def test_db():
    """Create test database"""
    Base.metadata.create_all(bind=engine)
    yield
    Base.metadata.drop_all(bind=engine)


@pytest.fixture(scope="function")
def db_session(test_db):
    """Create a fresh database session for each test"""
    connection = engine.connect()
    transaction = connection.begin()
    session = TestingSessionLocal(bind=connection)
    
    yield session
    
    session.close()
    transaction.rollback()
    connection.close()


@pytest.fixture(scope="session")
def test_client():
    """Create test client"""
    app.dependency_overrides[get_db] = override_get_db
    
    with TestClient(app) as client:
        yield client
    
    app.dependency_overrides.clear()


@pytest.fixture(scope="session")
def temp_storage():
    """Create temporary storage directories for testing"""
    temp_dir = tempfile.mkdtemp()
    
    # Create subdirectories
    upload_dir = os.path.join(temp_dir, "uploads")
    generated_dir = os.path.join(temp_dir, "generated")
    templates_dir = os.path.join(temp_dir, "templates")
    
    os.makedirs(upload_dir)
    os.makedirs(generated_dir)
    os.makedirs(templates_dir)
    
    # Override settings
    original_upload_dir = settings.upload_dir
    original_generated_dir = settings.generated_dir
    original_templates_dir = settings.templates_dir
    
    settings.upload_dir = upload_dir
    settings.generated_dir = generated_dir
    settings.templates_dir = templates_dir
    
    yield {
        "temp_dir": temp_dir,
        "upload_dir": upload_dir,
        "generated_dir": generated_dir,
        "templates_dir": templates_dir
    }
    
    # Restore settings
    settings.upload_dir = original_upload_dir
    settings.generated_dir = original_generated_dir
    settings.templates_dir = original_templates_dir
    
    # Clean up
    shutil.rmtree(temp_dir, ignore_errors=True)


@pytest.fixture
def sample_powerpoint_request():
    """Sample PowerPoint request for testing"""
    from app.models.powerpoint import (
        PowerPointRequest, SlideData, TextElement, ImageElement,
        Position, Color, Font
    )
    
    return PowerPointRequest(
        title="Test Presentation",
        slides=[
            SlideData(
                title="Test Slide 1",
                texts=[
                    TextElement(
                        content="Test text content",
                        position=Position(x=1.0, y=1.0, width=5.0, height=2.0),
                        font=Font(
                            name="Arial",
                            size=14,
                            color=Color(r=0, g=0, b=0)
                        )
                    )
                ]
            )
        ],
        author="Test Author"
    )


@pytest.fixture
def sample_image_data():
    """Sample image data for testing"""
    from PIL import Image
    import io
    
    # Create a simple test image
    img = Image.new('RGB', (100, 100), color='red')
    img_bytes = io.BytesIO()
    img.save(img_bytes, format='PNG')
    img_bytes.seek(0)
    
    return img_bytes.getvalue()


@pytest.fixture
def sample_powerpoint_data():
    """Sample PowerPoint data for testing"""
    # Create a minimal PPTX file for testing
    from pptx import Presentation
    import io
    
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "Test Slide"
    
    ppt_bytes = io.BytesIO()
    prs.save(ppt_bytes)
    ppt_bytes.seek(0)
    
    return ppt_bytes.getvalue()


@pytest.fixture
def mock_file_upload():
    """Mock file upload for testing"""
    from fastapi import UploadFile
    import io
    
    def create_mock_upload(filename: str, content: bytes, content_type: str):
        file_obj = io.BytesIO(content)
        return UploadFile(
            filename=filename,
            file=file_obj,
            size=len(content),
            headers={"content-type": content_type}
        )
    
    return create_mock_upload


# Test data constants
TEST_COLORS = {
    "red": {"r": 255, "g": 0, "b": 0},
    "green": {"r": 0, "g": 255, "b": 0},
    "blue": {"r": 0, "g": 0, "b": 255},
    "black": {"r": 0, "g": 0, "b": 0},
    "white": {"r": 255, "g": 255, "b": 255}
}

TEST_POSITIONS = {
    "top_left": {"x": 0.5, "y": 0.5, "width": 3.0, "height": 1.0},
    "center": {"x": 2.0, "y": 3.0, "width": 4.0, "height": 2.0},
    "bottom_right": {"x": 5.0, "y": 6.0, "width": 2.0, "height": 1.5}
}

TEST_FONTS = {
    "arial_small": {"name": "Arial", "size": 10},
    "arial_medium": {"name": "Arial", "size": 14},
    "arial_large": {"name": "Arial", "size": 20},
    "calibri_medium": {"name": "Calibri", "size": 14}
}


@pytest.fixture
def test_constants():
    """Provide test constants"""
    return {
        "colors": TEST_COLORS,
        "positions": TEST_POSITIONS,
        "fonts": TEST_FONTS
    }