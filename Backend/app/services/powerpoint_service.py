from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.slide import Slide
from pptx.shapes.shapetree import SlideShapes
import os
import uuid
import base64
import tempfile
import shutil
import logging
from datetime import datetime, timedelta
from typing import Optional, List, Dict
from PIL import Image
import io

logger = logging.getLogger(__name__)

from ..models.powerpoint import (
    PowerPointRequest, PowerPointModifyRequest, SlideData,
    TextElement, ImageElement, ShapeElement, LineElement,
    Position, Color, Font, Animation
)
from ..models.enums import (
    TextAlignment, ShapeType, SlideLayout, LineStyle,
    AnimationType, SlideTransition
)
from ..config import settings
from .animation_service import AnimationService
from ..utils.pptx_helpers import get_fallback_shape_map


class PowerPointService:
    
    def __init__(self):
        self.animation_service = AnimationService()
    
    async def create_presentation(self, request: PowerPointRequest) -> str:
        """Create a new PowerPoint presentation"""
        try:
            # Create new presentation
            if request.template_id:
                template_path = os.path.join(settings.templates_dir, f"{request.template_id}.pptx")
                if os.path.exists(template_path):
                    prs = Presentation(template_path)
                else:
                    prs = Presentation()
            else:
                prs = Presentation()
            
            # Set presentation properties
            if hasattr(prs.core_properties, 'title'):
                prs.core_properties.title = request.title
            if hasattr(prs.core_properties, 'author'):
                prs.core_properties.author = request.author
            if hasattr(prs.core_properties, 'subject'):
                prs.core_properties.subject = request.company
            
            # Clear existing slides if using template
            if request.template_id and len(prs.slides) > 0:
                # Keep the first slide as master layout reference
                while len(prs.slides) > 1:
                    rId = prs.slides._sldIdLst[-1].rId
                    prs.part.drop_rel(rId)
                    del prs.slides._sldIdLst[-1]
            
            # Generate filepath early for animation tracking
            file_id = str(uuid.uuid4())
            filename = f"{file_id}_{request.title.replace(' ', '_')}.pptx"
            filepath = os.path.join(settings.generated_dir, filename)
            
            # Add slides with animation tracking
            for i, slide_data in enumerate(request.slides):
                slide = await self._add_slide(prs, slide_data)
                slide._file_path = filepath  # Set filepath for animations
                await self._populate_slide(slide, slide_data, i + 1, filepath)  # Pass slide number and filepath
                # Finalize animations for this slide
                self.animation_service.finalize_slide_animations(slide)
            
            # Apply theme colors if provided
            if request.theme_colors:
                self._apply_theme_colors(prs, request.theme_colors)
            
            # Save presentation (filepath already generated above)
            
            prs.save(filepath)
            
            # Process animations after saving (using direct file path)
            success = self.animation_service.process_file_animations(filepath)
            print(f"Animation processing result: {success}")
            
            return file_id, filename, filepath
            
        except Exception as e:
            raise Exception(f"Erreur lors de la création de la présentation: {str(e)}")
    
    async def modify_presentation(self, file_path: str, modifications: PowerPointModifyRequest) -> str:
        """Modify an existing PowerPoint presentation"""
        try:
            # Load existing presentation
            prs = Presentation(file_path)
            
            # Apply text modifications
            for text_mod in modifications.text_modifications:
                await self._modify_text(prs, text_mod)
            
            # Remove slides if specified
            if modifications.remove_slides:
                await self._remove_slides(prs, modifications.remove_slides)
            
            # Add new elements to slides
            if modifications.add_elements:
                for slide_index, slide_data in modifications.add_elements.items():
                    if slide_index < len(prs.slides):
                        slide = prs.slides[slide_index]
                        await self._add_elements_to_slide(slide, slide_data)
            
            # Reorder slides if specified
            if modifications.slide_order:
                await self._reorder_slides(prs, modifications.slide_order)
            
            # Save modified presentation
            file_id = str(uuid.uuid4())
            filename = f"{file_id}_modified.pptx"
            filepath = os.path.join(settings.generated_dir, filename)
            
            prs.save(filepath)
            
            return file_id, filename, filepath
            
        except Exception as e:
            raise Exception(f"Erreur lors de la modification de la présentation: {str(e)}")
    
    async def _add_slide(self, prs: Presentation, slide_data: SlideData) -> Slide:
        """Add a new slide to the presentation"""
        layout_map = {
            SlideLayout.TITLE: 0,
            SlideLayout.TITLE_CONTENT: 1,
            SlideLayout.CONTENT: 2,
            SlideLayout.BLANK: 6,
            SlideLayout.TWO_CONTENT: 3,
            SlideLayout.COMPARISON: 4,
            SlideLayout.PICTURE_CAPTION: 5,
            SlideLayout.SECTION_HEADER: 7,
            SlideLayout.TITLE_ONLY: 8
        }
        
        layout_index = layout_map.get(slide_data.layout, 6)  # Default to blank
        
        # Ensure layout index exists
        if layout_index >= len(prs.slide_layouts):
            layout_index = 0
        
        slide_layout = prs.slide_layouts[layout_index]
        slide = prs.slides.add_slide(slide_layout)
        
        # Set slide title if provided and layout supports it
        if slide_data.title and hasattr(slide, 'shapes') and slide.shapes.title:
            slide.shapes.title.text = slide_data.title
        
        # Set background color
        if slide_data.background_color:
            background = slide.background
            fill = background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(
                slide_data.background_color.r,
                slide_data.background_color.g,
                slide_data.background_color.b
            )
        
        # Set background image
        if slide_data.background_image:
            await self._set_slide_background_image(slide, slide_data.background_image)
        
        # Set slide transition
        if slide_data.transition:
            self._set_slide_transition(slide, slide_data.transition, slide_data.transition_duration)
        
        return slide
    
    async def _populate_slide(self, slide: Slide, slide_data: SlideData, slide_num: int = 1, file_path: str = None):
        """Populate slide with elements"""
        # Store slide number for animation processing
        slide._slide_number = slide_num
        
        # Add text elements
        for text_elem in slide_data.texts:
            await self.add_text_element(slide, text_elem, slide_num, file_path)
        
        # Add image elements
        for image_elem in slide_data.images:
            await self.add_image_element(slide, image_elem, slide_num, file_path)
        
        # Add shape elements
        for shape_elem in slide_data.shapes:
            await self.add_shape_element(slide, shape_elem, slide_num, file_path)
        
        # Add line elements
        for line_elem in slide_data.lines:
            await self.add_line_element(slide, line_elem, slide_num, file_path)
    
    async def add_text_element(self, slide: Slide, element: TextElement, slide_num: int = 1, file_path: str = None):
        """Add a text element to a slide"""
        try:
            # Create text box
            left = Inches(element.position.x)
            top = Inches(element.position.y)
            width = Inches(element.position.width)
            height = Inches(element.position.height)
            
            textbox = slide.shapes.add_textbox(left, top, width, height)
            text_frame = textbox.text_frame
            
            # Set text content
            text_frame.text = element.content
            
            # Configure text frame
            text_frame.margin_left = Inches(element.margin)
            text_frame.margin_right = Inches(element.margin)
            text_frame.margin_top = Inches(element.margin)
            text_frame.margin_bottom = Inches(element.margin)
            
            # Set line spacing
            if hasattr(text_frame, 'line_spacing'):
                text_frame.line_spacing = element.line_spacing
            
            # Format paragraph
            paragraph = text_frame.paragraphs[0]
            
            # Set alignment
            alignment_map = {
                TextAlignment.LEFT: PP_ALIGN.LEFT,
                TextAlignment.CENTER: PP_ALIGN.CENTER,
                TextAlignment.RIGHT: PP_ALIGN.RIGHT,
                TextAlignment.JUSTIFY: PP_ALIGN.JUSTIFY
            }
            paragraph.alignment = alignment_map.get(element.alignment, PP_ALIGN.LEFT)
            
            # Format font
            run = paragraph.runs[0] if paragraph.runs else paragraph.runs.add()
            font = run.font
            font.name = element.font.name
            font.size = Pt(element.font.size)
            font.bold = element.font.bold
            font.italic = element.font.italic
            font.underline = element.font.underline
            font.color.rgb = RGBColor(
                element.font.color.r,
                element.font.color.g,
                element.font.color.b
            )
            
            # Set background color
            if element.background_color:
                fill = textbox.fill
                fill.solid()
                fill.fore_color.rgb = RGBColor(
                    element.background_color.r,
                    element.background_color.g,
                    element.background_color.b
                )
            
            # Set border
            if element.border_color and element.border_width > 0:
                line = textbox.line
                line.color.rgb = RGBColor(
                    element.border_color.r,
                    element.border_color.g,
                    element.border_color.b
                )
                line.width = Pt(element.border_width)
            
            # Add animation (store for post-processing)
            if element.animation:
                # Store animation for post-processing
                animation_file_path = file_path or getattr(slide, '_file_path', None)
                if animation_file_path:
                    self.animation_service.store_animation_for_file(animation_file_path, slide_num, textbox, element.animation)
                    print(f"Stored text animation for slide {slide_num}, file: {animation_file_path}")
                else:
                    print("Warning: No file path available for animation storage")
            
        except Exception as e:
            raise Exception(f"Erreur lors de l'ajout du texte: {str(e)}")
    
    async def add_image_element(self, slide: Slide, element: ImageElement, slide_num: int = 1, file_path: str = None):
        """Add an image element to a slide"""
        try:
            image_data = None
            temp_file = None
            
            # Get image data
            if element.base64_data:
                image_data = base64.b64decode(element.base64_data)
            elif element.file_path:
                if os.path.exists(element.file_path):
                    with open(element.file_path, 'rb') as f:
                        image_data = f.read()
                else:
                    raise Exception(f"Fichier image non trouvé: {element.file_path}")
            
            if not image_data:
                raise Exception("Aucune donnée image fournie")
            
            # Process image if needed
            image_data = await self._process_image(image_data, element)
            
            # Create temporary file
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.png')
            temp_file.write(image_data)
            temp_file.close()
            
            # Add image to slide
            left = Inches(element.position.x)
            top = Inches(element.position.y)
            width = Inches(element.position.width)
            height = Inches(element.position.height)
            
            picture = slide.shapes.add_picture(temp_file.name, left, top, width, height)
            
            # Set rotation
            if element.rotation != 0:
                picture.rotation = element.rotation
            
            # Set border
            if element.border_color and element.border_width > 0:
                line = picture.line
                line.color.rgb = RGBColor(
                    element.border_color.r,
                    element.border_color.g,
                    element.border_color.b
                )
                line.width = Pt(element.border_width)
            
            # Add animation (store for post-processing)
            if element.animation:
                # Store animation for post-processing
                animation_file_path = file_path or getattr(slide, '_file_path', None)
                if animation_file_path:
                    self.animation_service.store_animation_for_file(animation_file_path, slide_num, picture, element.animation)
                    print(f"Stored image animation for slide {slide_num}, file: {animation_file_path}")
                else:
                    print("Warning: No file path available for animation storage")
            
            # Cleanup
            if temp_file:
                try:
                    os.unlink(temp_file.name)
                except:
                    pass
            
        except Exception as e:
            # Cleanup on error
            if temp_file:
                try:
                    os.unlink(temp_file.name)
                except:
                    pass
            raise Exception(f"Erreur lors de l'ajout de l'image: {str(e)}")
    
    async def add_shape_element(self, slide: Slide, element: ShapeElement, slide_num: int = 1, file_path: str = None):
        """Add a shape element to a slide"""
        try:
            # Get safe shape mapping with fallbacks
            fallback_map = get_fallback_shape_map()
            
            # Map our shape types to MSO_SHAPE constants
            shape_type_str = element.shape_type.value.lower()
            mso_shape_name = fallback_map.get(shape_type_str, 'RECTANGLE')
            
            # Get the actual MSO_SHAPE constant
            try:
                mso_shape = getattr(MSO_SHAPE, mso_shape_name)
            except AttributeError:
                # Fallback to rectangle if shape not available
                mso_shape = MSO_SHAPE.RECTANGLE
                logger.warning(f"Shape {element.shape_type} not available, using rectangle")
            
            # Add shape
            left = Inches(element.position.x)
            top = Inches(element.position.y)
            width = Inches(element.position.width)
            height = Inches(element.position.height)
            
            shape = slide.shapes.add_shape(mso_shape, left, top, width, height)
            
            # Set fill color
            if element.fill_color:
                fill = shape.fill
                fill.solid()
                fill.fore_color.rgb = RGBColor(
                    element.fill_color.r,
                    element.fill_color.g,
                    element.fill_color.b
                )
            else:
                shape.fill.background()
            
            # Set border
            if element.border_color and element.border_width > 0:
                line = shape.line
                line.color.rgb = RGBColor(
                    element.border_color.r,
                    element.border_color.g,
                    element.border_color.b
                )
                line.width = Pt(element.border_width)
            
            # Set rotation
            if element.rotation != 0:
                shape.rotation = element.rotation
            
            # Add text to shape if provided
            if element.text_content:
                if shape.has_text_frame:
                    text_frame = shape.text_frame
                    text_frame.text = element.text_content
                    
                    if element.text_font:
                        paragraph = text_frame.paragraphs[0]
                        run = paragraph.runs[0] if paragraph.runs else paragraph.runs.add()
                        font = run.font
                        font.name = element.text_font.name
                        font.size = Pt(element.text_font.size)
                        font.bold = element.text_font.bold
                        font.italic = element.text_font.italic
                        font.color.rgb = RGBColor(
                            element.text_font.color.r,
                            element.text_font.color.g,
                            element.text_font.color.b
                        )
            
            # Add shadow if requested
            if element.shadow:
                shadow = shape.shadow
                shadow.inherit = False
                shadow.style = 'outer'
                shadow.blur_radius = Pt(4)
                shadow.distance = Pt(3)
                shadow.angle = 315
            
            # Add animation (store for post-processing)
            if element.animation:
                # Store animation for post-processing
                animation_file_path = file_path or getattr(slide, '_file_path', None)
                if animation_file_path:
                    self.animation_service.store_animation_for_file(animation_file_path, slide_num, shape, element.animation)
                    print(f"Stored shape animation for slide {slide_num}, file: {animation_file_path}")
                else:
                    print("Warning: No file path available for animation storage")
            
        except Exception as e:
            raise Exception(f"Erreur lors de l'ajout de la forme: {str(e)}")
    
    async def add_line_element(self, slide: Slide, element: LineElement, slide_num: int = 1, file_path: str = None):
        """Add a line element to a slide"""
        try:
            # Calculate line position and dimensions
            left = Inches(min(element.start_x, element.end_x))
            top = Inches(min(element.start_y, element.end_y))
            width = Inches(abs(element.end_x - element.start_x))
            height = Inches(abs(element.end_y - element.start_y))
            
            # Add connector (line)
            connector = slide.shapes.add_connector(
                1,  # Straight connector
                left, top, left + width, top + height
            )
            
            # Set line properties
            line = connector.line
            line.color.rgb = RGBColor(element.color.r, element.color.g, element.color.b)
            line.width = Pt(element.width)
            
            # Set line style
            style_map = {
                LineStyle.SOLID: MSO_LINE_DASH_STYLE.SOLID,
                LineStyle.DASHED: MSO_LINE_DASH_STYLE.DASH,
                LineStyle.DOTTED: MSO_LINE_DASH_STYLE.ROUND_DOT,
                LineStyle.DASH_DOT: MSO_LINE_DASH_STYLE.DASH_DOT,
                LineStyle.DASH_DOT_DOT: MSO_LINE_DASH_STYLE.DASH_DOT_DOT
            }
            line.dash_style = style_map.get(element.style, MSO_LINE_DASH_STYLE.SOLID)
            
            # Add arrows if specified
            if element.arrow_start:
                line.begin_arrowhead_style = 1
            if element.arrow_end:
                line.end_arrowhead_style = 1
            
            # Add animation (store for post-processing)
            if element.animation:
                # Store animation for post-processing
                animation_file_path = file_path or getattr(slide, '_file_path', None)
                if animation_file_path:
                    self.animation_service.store_animation_for_file(animation_file_path, slide_num, connector, element.animation)
                    print(f"Stored line animation for slide {slide_num}, file: {animation_file_path}")
                else:
                    print("Warning: No file path available for animation storage")
            
        except Exception as e:
            raise Exception(f"Erreur lors de l'ajout de la ligne: {str(e)}")
    
    async def _process_image(self, image_data: bytes, element: ImageElement) -> bytes:
        """Process image data (resize, crop, etc.)"""
        try:
            # Open image with PIL
            image = Image.open(io.BytesIO(image_data))
            
            # Apply crop if specified
            if element.crop_box:
                crop_coords = (
                    int(element.crop_box.get('left', 0)),
                    int(element.crop_box.get('top', 0)),
                    int(element.crop_box.get('right', image.width)),
                    int(element.crop_box.get('bottom', image.height))
                )
                image = image.crop(crop_coords)
            
            # Convert to RGB if needed
            if image.mode in ('RGBA', 'LA', 'P'):
                background = Image.new('RGB', image.size, (255, 255, 255))
                if image.mode == 'P':
                    image = image.convert('RGBA')
                background.paste(image, mask=image.split()[-1] if image.mode in ('RGBA', 'LA') else None)
                image = background
            
            # Save processed image
            output = io.BytesIO()
            image.save(output, format='PNG', optimize=True)
            return output.getvalue()
            
        except Exception as e:
            # Return original data if processing fails
            return image_data
    
    def _apply_theme_colors(self, prs: Presentation, theme_colors: Dict[str, Color]):
        """Apply custom theme colors to presentation"""
        try:
            # This is a simplified implementation
            # Full theme color implementation would require more complex manipulation
            pass
        except Exception:
            pass
    
    def _set_slide_transition(self, slide: Slide, transition: SlideTransition, duration: float):
        """Set slide transition"""
        try:
            # Basic transition setting (limited by python-pptx capabilities)
            pass
        except Exception:
            pass
    
    async def _set_slide_background_image(self, slide: Slide, image_path: str):
        """Set slide background image"""
        try:
            if os.path.exists(image_path):
                # This is a complex operation that requires low-level manipulation
                # For now, we'll skip this implementation
                pass
        except Exception:
            pass
    
    async def _modify_text(self, prs: Presentation, text_mod):
        """Modify text in presentation"""
        try:
            if text_mod.slide_index >= len(prs.slides):
                return
            
            slide = prs.slides[text_mod.slide_index]
            
            # Find and replace text in all shapes
            for shape in slide.shapes:
                if hasattr(shape, 'text_frame'):
                    text_frame = shape.text_frame
                    if text_mod.search_text:
                        # Replace specific text
                        current_text = text_frame.text
                        if (not text_mod.match_case and text_mod.search_text.lower() in current_text.lower()) or \
                           (text_mod.match_case and text_mod.search_text in current_text):
                            
                            if text_mod.match_case:
                                new_text = current_text.replace(text_mod.search_text, text_mod.new_text)
                            else:
                                # Case-insensitive replace
                                import re
                                pattern = re.compile(re.escape(text_mod.search_text), re.IGNORECASE)
                                new_text = pattern.sub(text_mod.new_text, current_text)
                            
                            text_frame.text = new_text
                    elif text_mod.text_placeholder_index is not None:
                        # Replace by placeholder index
                        text_frame.text = text_mod.new_text
            
        except Exception as e:
            raise Exception(f"Erreur lors de la modification du texte: {str(e)}")
    
    async def _remove_slides(self, prs: Presentation, slide_indices: List[int]):
        """Remove slides from presentation"""
        try:
            # Sort in reverse order to maintain indices
            for slide_index in sorted(slide_indices, reverse=True):
                if 0 <= slide_index < len(prs.slides):
                    rId = prs.slides._sldIdLst[slide_index].rId
                    prs.part.drop_rel(rId)
                    del prs.slides._sldIdLst[slide_index]
        except Exception as e:
            raise Exception(f"Erreur lors de la suppression des slides: {str(e)}")
    
    async def _add_elements_to_slide(self, slide: Slide, slide_data: SlideData):
        """Add new elements to existing slide"""
        await self._populate_slide(slide, slide_data)
    
    async def _reorder_slides(self, prs: Presentation, new_order: List[int]):
        """Reorder slides in presentation"""
        try:
            # This is a complex operation that requires low-level XML manipulation
            # For now, we'll provide a basic implementation
            if len(new_order) != len(prs.slides):
                raise Exception("L'ordre des slides doit contenir tous les indices")
            
            # Validate indices
            for i in new_order:
                if not (0 <= i < len(prs.slides)):
                    raise Exception(f"Index de slide invalide: {i}")
            
            # This would require complex slide reordering logic
            # Left as a placeholder for full implementation
            
        except Exception as e:
            raise Exception(f"Erreur lors de la réorganisation des slides: {str(e)}")
    
    async def get_slide_count(self, file_path: str) -> int:
        """Get number of slides in a presentation"""
        try:
            prs = Presentation(file_path)
            return len(prs.slides)
        except Exception:
            return 0
    
    async def extract_text(self, file_path: str) -> List[str]:
        """Extract text from all slides"""
        try:
            prs = Presentation(file_path)
            texts = []
            
            for slide in prs.slides:
                slide_text = []
                for shape in slide.shapes:
                    if hasattr(shape, 'text'):
                        slide_text.append(shape.text)
                texts.append('\n'.join(slide_text))
            
            return texts
        except Exception as e:
            raise Exception(f"Erreur lors de l'extraction du texte: {str(e)}")
    
    async def generate_preview_images(self, file_path: str) -> List[str]:
        """Generate preview images for slides"""
        try:
            # This would require additional libraries like python-pptx-interface
            # or conversion tools. For now, return empty list
            return []
        except Exception:
            return []