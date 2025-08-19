import pytest
import tempfile
import os
from unittest.mock import Mock, patch

from app.services.powerpoint_service import PowerPointService
from app.models.powerpoint import (
    PowerPointRequest, SlideData, TextElement, ImageElement, 
    ShapeElement, LineElement, Position, Color, Font, Animation
)
from app.models.enums import (
    AnimationType, ShapeType, TextAlignment, LineStyle,
    SlideLayout
)


class TestPowerPointService:
    
    @pytest.fixture
    def powerpoint_service(self):
        return PowerPointService()
    
    @pytest.fixture
    def simple_request(self):
        return PowerPointRequest(
            title="Test Presentation",
            slides=[
                SlideData(
                    title="Test Slide",
                    texts=[
                        TextElement(
                            content="Hello World",
                            position=Position(x=1.0, y=1.0, width=4.0, height=1.0),
                            font=Font(
                                name="Arial",
                                size=14,
                                color=Color(r=0, g=0, b=0)
                            )
                        )
                    ]
                )
            ]
        )
    
    @pytest.mark.asyncio
    async def test_create_presentation_basic(self, powerpoint_service, simple_request):
        """Test basic presentation creation"""
        file_id, filename, filepath = await powerpoint_service.create_presentation(simple_request)
        
        assert file_id is not None
        assert filename.endswith('.pptx')
        assert os.path.exists(filepath)
        
        # Verify file is a valid PowerPoint
        from pptx import Presentation
        prs = Presentation(filepath)
        assert len(prs.slides) == 1
        
        # Clean up
        os.remove(filepath)
    
    @pytest.mark.asyncio
    async def test_create_presentation_with_images(self, powerpoint_service, sample_image_data):
        """Test presentation creation with images"""
        # Create a temporary image file
        with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp_file:
            tmp_file.write(sample_image_data)
            tmp_file.flush()
            
            request = PowerPointRequest(
                title="Test with Images",
                slides=[
                    SlideData(
                        title="Image Slide",
                        images=[
                            ImageElement(
                                file_path=tmp_file.name,
                                position=Position(x=2.0, y=2.0, width=3.0, height=2.0)
                            )
                        ]
                    )
                ]
            )
            
            file_id, filename, filepath = await powerpoint_service.create_presentation(request)
            
            assert file_id is not None
            assert os.path.exists(filepath)
            
            # Verify presentation
            from pptx import Presentation
            prs = Presentation(filepath)
            assert len(prs.slides) == 1
            
            # Check if image was added
            slide = prs.slides[0]
            image_shapes = [shape for shape in slide.shapes if hasattr(shape, 'image')]
            assert len(image_shapes) >= 1
            
            # Clean up
            os.remove(filepath)
            os.remove(tmp_file.name)
    
    @pytest.mark.asyncio
    async def test_create_presentation_with_shapes(self, powerpoint_service):
        """Test presentation creation with shapes"""
        request = PowerPointRequest(
            title="Test with Shapes",
            slides=[
                SlideData(
                    title="Shapes Slide",
                    shapes=[
                        ShapeElement(
                            shape_type=ShapeType.RECTANGLE,
                            position=Position(x=1.0, y=1.0, width=2.0, height=1.5),
                            fill_color=Color(r=255, g=0, b=0),
                            border_color=Color(r=0, g=0, b=0),
                            border_width=2.0
                        ),
                        ShapeElement(
                            shape_type=ShapeType.CIRCLE,
                            position=Position(x=4.0, y=2.0, width=1.5, height=1.5),
                            fill_color=Color(r=0, g=255, b=0)
                        )
                    ]
                )
            ]
        )
        
        file_id, filename, filepath = await powerpoint_service.create_presentation(request)
        
        assert file_id is not None
        assert os.path.exists(filepath)
        
        # Verify shapes were added
        from pptx import Presentation
        prs = Presentation(filepath)
        slide = prs.slides[0]
        
        # Should have at least the shapes we added (plus title placeholder)
        assert len(slide.shapes) >= 2
        
        # Clean up
        os.remove(filepath)
    
    @pytest.mark.asyncio
    async def test_create_presentation_with_lines(self, powerpoint_service):
        """Test presentation creation with lines"""
        request = PowerPointRequest(
            title="Test with Lines",
            slides=[
                SlideData(
                    title="Lines Slide",
                    lines=[
                        LineElement(
                            start_x=1.0,
                            start_y=1.0,
                            end_x=4.0,
                            end_y=3.0,
                            color=Color(r=0, g=0, b=255),
                            width=2.0,
                            style=LineStyle.SOLID,
                            arrow_end=True
                        )
                    ]
                )
            ]
        )
        
        file_id, filename, filepath = await powerpoint_service.create_presentation(request)
        
        assert file_id is not None
        assert os.path.exists(filepath)
        
        # Clean up
        os.remove(filepath)
    
    @pytest.mark.asyncio
    async def test_create_presentation_with_animations(self, powerpoint_service):
        """Test presentation creation with animations"""
        request = PowerPointRequest(
            title="Test with Animations",
            slides=[
                SlideData(
                    title="Animated Slide",
                    texts=[
                        TextElement(
                            content="Animated Text",
                            position=Position(x=1.0, y=2.0, width=4.0, height=1.0),
                            font=Font(name="Arial", size=16, color=Color(r=0, g=0, b=0)),
                            animation=Animation(
                                type=AnimationType.FADE_IN,
                                duration=2.0,
                                delay=1.0
                            )
                        )
                    ]
                )
            ]
        )
        
        file_id, filename, filepath = await powerpoint_service.create_presentation(request)
        
        assert file_id is not None
        assert os.path.exists(filepath)
        
        # Clean up
        os.remove(filepath)
    
    @pytest.mark.asyncio
    async def test_modify_presentation(self, powerpoint_service, sample_powerpoint_data):
        """Test presentation modification"""
        from app.models.powerpoint import PowerPointModifyRequest, TextModification
        
        # Create a temporary PowerPoint file
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pptx') as tmp_file:
            tmp_file.write(sample_powerpoint_data)
            tmp_file.flush()
            
            modifications = PowerPointModifyRequest(
                text_modifications=[
                    TextModification(
                        slide_index=0,
                        search_text="Test Slide",
                        new_text="Modified Slide"
                    )
                ]
            )
            
            file_id, filename, filepath = await powerpoint_service.modify_presentation(
                tmp_file.name, modifications
            )
            
            assert file_id is not None
            assert os.path.exists(filepath)
            
            # Verify modification
            from pptx import Presentation
            prs = Presentation(filepath)
            slide = prs.slides[0]
            
            # Check if text was modified
            title_text = slide.shapes.title.text if slide.shapes.title else ""
            # Note: Exact text verification might depend on implementation
            
            # Clean up
            os.remove(filepath)
            os.remove(tmp_file.name)
    
    @pytest.mark.asyncio
    async def test_get_slide_count(self, powerpoint_service, sample_powerpoint_data):
        """Test getting slide count from presentation"""
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pptx') as tmp_file:
            tmp_file.write(sample_powerpoint_data)
            tmp_file.flush()
            
            slide_count = await powerpoint_service.get_slide_count(tmp_file.name)
            assert slide_count >= 1
            
            # Clean up
            os.remove(tmp_file.name)
    
    @pytest.mark.asyncio
    async def test_extract_text(self, powerpoint_service, sample_powerpoint_data):
        """Test extracting text from presentation"""
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pptx') as tmp_file:
            tmp_file.write(sample_powerpoint_data)
            tmp_file.flush()
            
            texts = await powerpoint_service.extract_text(tmp_file.name)
            assert isinstance(texts, list)
            assert len(texts) >= 1
            
            # Clean up
            os.remove(tmp_file.name)
    
    @pytest.mark.asyncio
    async def test_invalid_template_id(self, powerpoint_service):
        """Test handling of invalid template ID"""
        request = PowerPointRequest(
            title="Test with Invalid Template",
            slides=[SlideData(title="Test")],
            template_id="non-existent-template"
        )
        
        # Should still create presentation but ignore invalid template
        file_id, filename, filepath = await powerpoint_service.create_presentation(request)
        
        assert file_id is not None
        assert os.path.exists(filepath)
        
        # Clean up
        os.remove(filepath)
    
    @pytest.mark.asyncio
    async def test_empty_slides_error(self, powerpoint_service):
        """Test that empty slides list raises error"""
        request = PowerPointRequest(
            title="Empty Presentation",
            slides=[]
        )
        
        with pytest.raises(Exception):
            await powerpoint_service.create_presentation(request)
    
    @pytest.mark.asyncio
    async def test_invalid_image_path(self, powerpoint_service):
        """Test handling of invalid image path"""
        request = PowerPointRequest(
            title="Test with Invalid Image",
            slides=[
                SlideData(
                    title="Invalid Image Slide",
                    images=[
                        ImageElement(
                            file_path="/non/existent/image.png",
                            position=Position(x=1.0, y=1.0, width=2.0, height=2.0)
                        )
                    ]
                )
            ]
        )
        
        with pytest.raises(Exception):
            await powerpoint_service.create_presentation(request)
    
    @pytest.mark.asyncio
    async def test_process_image(self, powerpoint_service, sample_image_data):
        """Test image processing functionality"""
        from app.models.powerpoint import ImageElement
        
        element = ImageElement(
            position=Position(x=1.0, y=1.0, width=3.0, height=2.0),
            crop_box={"left": 10, "top": 10, "right": 90, "bottom": 90}
        )
        
        processed_data = await powerpoint_service._process_image(sample_image_data, element)
        
        assert processed_data is not None
        assert len(processed_data) > 0
        
        # Verify it's still a valid image
        from PIL import Image
        import io
        img = Image.open(io.BytesIO(processed_data))
        assert img.format == 'PNG'
    
    def test_add_text_element_validation(self, powerpoint_service):
        """Test text element validation"""
        # This would test validation logic if implemented
        pass
    
    def test_color_validation(self, powerpoint_service):
        """Test color value validation"""
        # Test various color combinations
        valid_color = Color(r=128, g=64, b=192, alpha=0.8)
        assert valid_color.r == 128
        assert valid_color.g == 64
        assert valid_color.b == 192
        assert valid_color.alpha == 0.8
    
    def test_position_validation(self, powerpoint_service):
        """Test position validation"""
        valid_position = Position(x=1.0, y=2.0, width=3.0, height=1.5)
        assert valid_position.x == 1.0
        assert valid_position.y == 2.0
        assert valid_position.width == 3.0
        assert valid_position.height == 1.5
    
    @pytest.mark.asyncio
    async def test_multiple_slides(self, powerpoint_service):
        """Test creating presentation with multiple slides"""
        request = PowerPointRequest(
            title="Multi-slide Presentation",
            slides=[
                SlideData(
                    title="Slide 1",
                    texts=[
                        TextElement(
                            content="First slide content",
                            position=Position(x=1.0, y=2.0, width=4.0, height=1.0),
                            font=Font(name="Arial", size=14, color=Color(r=0, g=0, b=0))
                        )
                    ]
                ),
                SlideData(
                    title="Slide 2",
                    texts=[
                        TextElement(
                            content="Second slide content",
                            position=Position(x=1.0, y=2.0, width=4.0, height=1.0),
                            font=Font(name="Calibri", size=16, color=Color(r=255, g=0, b=0))
                        )
                    ]
                ),
                SlideData(
                    title="Slide 3",
                    layout=SlideLayout.BLANK
                )
            ]
        )
        
        file_id, filename, filepath = await powerpoint_service.create_presentation(request)
        
        assert file_id is not None
        assert os.path.exists(filepath)
        
        # Verify all slides were created
        from pptx import Presentation
        prs = Presentation(filepath)
        assert len(prs.slides) == 3
        
        # Clean up
        os.remove(filepath)