from pptx.shapes.base import BaseShape
from pptx.slide import Slide
from typing import Optional, Dict, Any, List
import xml.etree.ElementTree as ET
from xml.dom import minidom
import uuid
from lxml import etree
import zipfile
import os
import tempfile
import shutil

from ..models.powerpoint import Animation
from ..models.enums import AnimationType, AnimationDirection, AnimationTrigger


class AnimationService:
    """Service for handling PowerPoint animations"""
    
    def __init__(self):
        self.pending_animations = {}  # Store animations by file path
        self.animation_map = {
            AnimationType.FADE_IN: {
                'presetID': '10',
                'presetClass': 'entrance',
                'presetSubtype': '0'
            },
            AnimationType.SLIDE_IN: {
                'presetID': '2', 
                'presetClass': 'entrance',
                'presetSubtype': '2'
            },
            AnimationType.FLY_IN: {
                'presetID': '2',
                'presetClass': 'entrance', 
                'presetSubtype': '8'
            },
            AnimationType.ZOOM_IN: {
                'presetID': '1',
                'presetClass': 'entrance',
                'presetSubtype': '0'
            },
            AnimationType.BOUNCE_IN: {
                'presetID': '26',
                'presetClass': 'entrance',
                'presetSubtype': '0'
            },
            AnimationType.ROTATE_IN: {
                'presetID': '32',
                'presetClass': 'entrance',
                'presetSubtype': '0'
            },
            AnimationType.TYPEWRITER: {
                'presetID': '37',
                'presetClass': 'entrance',
                'presetSubtype': '0'
            },
            AnimationType.APPEAR: {
                'presetID': '1',
                'presetClass': 'entrance',
                'presetSubtype': '0'
            },
            AnimationType.DISSOLVE: {
                'presetID': '40',
                'presetClass': 'entrance',
                'presetSubtype': '0'
            },
            AnimationType.WIPE: {
                'presetID': '5',
                'presetClass': 'entrance',
                'presetSubtype': '1'
            }
        }
        
        self.direction_map = {
            AnimationDirection.LEFT: '1',
            AnimationDirection.RIGHT: '2',
            AnimationDirection.TOP: '4',
            AnimationDirection.BOTTOM: '8',
            AnimationDirection.TOP_LEFT: '5',
            AnimationDirection.TOP_RIGHT: '6',
            AnimationDirection.BOTTOM_LEFT: '9',
            AnimationDirection.BOTTOM_RIGHT: '10'
        }
        
        self.trigger_map = {
            AnimationTrigger.ON_CLICK: 'onClickMode',
            AnimationTrigger.AUTO: 'afterPreviousMode',
            AnimationTrigger.WITH_PREVIOUS: 'withPreviousMode',
            AnimationTrigger.AFTER_PREVIOUS: 'afterPreviousMode'
        }
    
    def add_animation(self, shape: BaseShape, animation: Animation) -> bool:
        """
        Add real PowerPoint animation to a shape
        """
        try:
            # Get animation settings
            anim_settings = self.animation_map.get(animation.type)
            if not anim_settings:
                print(f"Animation type {animation.type} not supported")
                return False
            
            # Store animation data for post-processing
            self._store_animation_data(shape, animation, anim_settings)
            
            return True
            
        except Exception as e:
            print(f"Erreur lors de l'ajout d'animation: {str(e)}")
            return False
    
    def _get_slide_from_shape(self, shape: BaseShape) -> Optional[Slide]:
        """Get the slide that contains the shape"""
        try:
            # Try to get slide from shape's parent
            if hasattr(shape, 'part') and hasattr(shape.part, 'slide'):
                return shape.part.slide
            
            # Alternative: check if shape has element and get slide from there
            if hasattr(shape, '_element') and shape._element is not None:
                slide_elem = shape._element
                while slide_elem is not None:
                    if slide_elem.tag.endswith('sld'):
                        # We found the slide element, now find the Slide object
                        # This is tricky, we'll use a different approach
                        break
                    slide_elem = slide_elem.getparent()
            
            # If we can't find it through normal means, we'll store it differently
            if hasattr(shape, '_slide_ref'):
                return shape._slide_ref
                
            return None
        except Exception as e:
            print(f"Error getting slide from shape: {str(e)}")
            return None
    
    def set_slide_reference(self, shape: BaseShape, slide: Slide):
        """Set slide reference for shape (helper method)"""
        try:
            shape._slide_ref = slide
        except:
            pass
    
    def _store_animation_data(self, shape: BaseShape, animation: Animation, anim_settings: Dict[str, str]):
        """Store animation data for XML processing"""
        try:
            # Store animation data as shape metadata for later processing
            if not hasattr(shape, '_animation_data'):
                shape._animation_data = {}
            
            shape._animation_data.update({
                'type': animation.type.value,
                'duration': animation.duration,
                'delay': animation.delay,
                'trigger': animation.trigger.value,
                'direction': animation.direction.value if animation.direction else None,
                'preset_id': anim_settings['presetID'],
                'preset_class': anim_settings['presetClass'],
                'preset_subtype': anim_settings['presetSubtype'],
                'shape_id': self._get_shape_id(shape)
            })
            
        except Exception as e:
            print(f"Erreur lors du stockage des données d'animation: {str(e)}")
    
    def _get_shape_id(self, shape: BaseShape) -> str:
        """Get or create shape ID for animation targeting"""
        try:
            # Try to get existing shape ID from python-pptx
            if hasattr(shape, 'shape_id') and shape.shape_id:
                return str(shape.shape_id)
            
            # Get from XML element directly
            if hasattr(shape, '_element') and shape._element is not None:
                shape_elem = shape._element
                
                # Look for id in various possible attributes
                for attr in ['id', 'Id', 'ID']:
                    if attr in shape_elem.attrib:
                        return shape_elem.attrib[attr]
                
                # Look for cNvPr (Common Non-Visual Properties) which contains the ID
                cnvpr = shape_elem.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}cNvPr')
                if cnvpr is not None and 'id' in cnvpr.attrib:
                    return cnvpr.attrib['id']
            
            # If we can't find an ID, generate a consistent one based on shape position
            if hasattr(shape, 'left') and hasattr(shape, 'top'):
                # Use position-based hash for consistency
                position_hash = hash((int(shape.left), int(shape.top))) % 100000
                return str(position_hash)
            
            # Last resort: generate new ID
            new_id = str(uuid.uuid4().int % 100000)
            return new_id
            
        except Exception as e:
            print(f"Error getting shape ID: {str(e)}")
            return str(uuid.uuid4().int % 100000)
    
    def _process_slide_animations(self, slide: Slide):
        """Process all animations for a slide and generate XML"""
        try:
            # Collect all animations from shapes
            animations = []
            for shape in slide.shapes:
                if hasattr(shape, '_animation_data'):
                    animations.append((shape, shape._animation_data))
            
            if not animations:
                return
            
            # Create or update timing structure
            self._create_timing_structure(slide, animations)
            
        except Exception as e:
            print(f"Erreur lors du traitement des animations: {str(e)}")
    
    def _create_timing_structure(self, slide: Slide, animations: List[tuple]):
        """Create PowerPoint timing XML structure using python-pptx compatible approach"""
        try:
            # Get slide XML element using python-pptx internal structure
            slide_elem = slide._element
            
            # Create timing XML string that will be inserted
            timing_xml = self._build_timing_xml(animations)
            
            # Parse the timing XML
            timing_root = etree.fromstring(timing_xml)
            
            # Find existing timing element and remove it
            existing_timing = slide_elem.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}timing')
            if existing_timing is not None:
                slide_elem.remove(existing_timing)
            
            # Add the new timing element to the slide
            slide_elem.append(timing_root)
            
            print(f"Created timing structure with {len(animations)} animations")
            
        except Exception as e:
            print(f"Erreur lors de la création de la structure timing: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def _build_timing_xml(self, animations: List[tuple]) -> str:
        """Build timing XML string for animations"""
        xml_parts = []
        xml_parts.append('<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">')
        xml_parts.append('  <p:tnLst>')
        xml_parts.append('    <p:seq concurrent="1" nextAc="seek">')
        xml_parts.append('      <p:cTn id="1" dur="indefinite" nodeType="mainSeq">')
        xml_parts.append('        <p:childTnLst>')
        
        # Add each animation
        node_id = 2
        for shape, anim_data in animations:
            anim_xml = self._build_animation_xml(shape, anim_data, node_id)
            xml_parts.append(f'          {anim_xml}')
            node_id += 2
        
        xml_parts.append('        </p:childTnLst>')
        xml_parts.append('      </p:cTn>')
        xml_parts.append('    </p:seq>')
        xml_parts.append('  </p:tnLst>')
        xml_parts.append('</p:timing>')
        
        return '\n'.join(xml_parts)
    
    def _build_animation_xml(self, shape: BaseShape, anim_data: Dict, node_id: int) -> str:
        """Build animation XML for a single shape"""
        shape_id = anim_data.get('shape_id', '1')
        preset_id = anim_data.get('preset_id', '1')
        preset_class = anim_data.get('preset_class', 'entrance')
        preset_subtype = anim_data.get('preset_subtype', '0')
        duration = int(anim_data.get('duration', 1.0) * 1000)
        delay = int(anim_data.get('delay', 0) * 1000)
        
        # Direction mapping
        direction = ''
        if anim_data.get('direction'):
            dir_val = self.direction_map.get(AnimationDirection(anim_data['direction']), '1')
            direction = f' dir="{dir_val}"'
        
        # Begin attribute
        begin_attr = f' begin="{delay}"' if delay > 0 else ''
        
        return f'''<p:seq>
            <p:cTn id="{node_id}" presetID="{preset_id}" presetClass="{preset_class}" presetSubtype="{preset_subtype}" dur="{duration}"{begin_attr}>
              <p:childTnLst>
                <p:animEffect transition="in" filter="{anim_data.get('type', 'fade')}"{direction}>
                  <p:cTn id="{node_id + 1}" dur="{duration}">
                    <p:tgtEl>
                      <p:spTgt spid="{shape_id}"/>
                    </p:tgtEl>
                  </p:cTn>
                </p:animEffect>
              </p:childTnLst>
            </p:cTn>
          </p:seq>'''
    
    # This method is now replaced by _build_animation_xml
    # Keeping for backwards compatibility but not used
    
    def set_slide_transition(self, slide: Slide, transition_type: str, duration: float = 1.0):
        """Set slide transition (limited implementation)"""
        try:
            # python-pptx has limited transition support
            # This would require low-level XML manipulation for full functionality
            
            # Store transition metadata
            if not hasattr(slide, '_transition_data'):
                slide._transition_data = {}
            
            slide._transition_data.update({
                'type': transition_type,
                'duration': duration
            })
            
            return True
            
        except Exception as e:
            print(f"Erreur lors de la configuration de la transition: {str(e)}")
            return False
    
    def remove_all_animations(self, slide: Slide):
        """Remove all animations from a slide"""
        try:
            for shape in slide.shapes:
                if hasattr(shape, '_animation_data'):
                    delattr(shape, '_animation_data')
            
            if hasattr(slide, '_transition_data'):
                delattr(slide, '_transition_data')
            
            return True
            
        except Exception as e:
            print(f"Erreur lors de la suppression des animations: {str(e)}")
            return False
    
    def get_animation_info(self, shape: BaseShape) -> Optional[Dict[str, Any]]:
        """Get animation information for a shape"""
        try:
            if hasattr(shape, '_animation_data'):
                return shape._animation_data.copy()
            return None
        except:
            return None
    
    def validate_animation(self, animation: Animation) -> bool:
        """Validate animation settings"""
        try:
            # Check if animation type is supported
            if animation.type not in self.animation_map:
                return False
            
            # Validate duration
            if not (0.1 <= animation.duration <= 10.0):
                return False
            
            # Validate delay
            if not (0.0 <= animation.delay <= 60.0):
                return False
            
            # Validate direction if provided
            if animation.direction and animation.direction not in self.direction_map:
                return False
            
            # Validate trigger
            if animation.trigger not in self.trigger_map:
                return False
            
            return True
            
        except:
            return False
    
    def create_animation_sequence(self, shapes_and_animations: list) -> bool:
        """Create a sequence of animations"""
        try:
            current_delay = 0.0
            
            for i, (shape, animation) in enumerate(shapes_and_animations):
                # Adjust timing for sequence
                if animation.trigger == AnimationTrigger.AUTO:
                    animation.delay = current_delay
                    current_delay += animation.duration
                elif animation.trigger == AnimationTrigger.AFTER_PREVIOUS:
                    animation.delay = current_delay + 0.5  # Small gap
                    current_delay = animation.delay + animation.duration
                
                # Add animation
                self.add_animation(shape, animation)
            
            return True
            
        except Exception as e:
            print(f"Erreur lors de la création de la séquence d'animations: {str(e)}")
            return False
    
    def copy_animations(self, source_shape: BaseShape, target_shape: BaseShape) -> bool:
        """Copy animations from source shape to target shape"""
        try:
            source_anim = self.get_animation_info(source_shape)
            if not source_anim:
                return False
            
            # Create animation object from stored data
            animation = Animation(
                type=AnimationType(source_anim['type']),
                duration=source_anim['duration'],
                delay=source_anim['delay'],
                trigger=AnimationTrigger(source_anim['trigger']),
                direction=AnimationDirection(source_anim['direction']) if source_anim['direction'] else None
            )
            
            return self.add_animation(target_shape, animation)
            
        except Exception as e:
            print(f"Erreur lors de la copie d'animations: {str(e)}")
            return False
    
    def get_supported_animations(self) -> Dict[str, Dict[str, str]]:
        """Get list of supported animations"""
        return self.animation_map.copy()
    
    def estimate_total_duration(self, slide: Slide) -> float:
        """Estimate total animation duration for a slide"""
        try:
            max_duration = 0.0
            
            for shape in slide.shapes:
                anim_info = self.get_animation_info(shape)
                if anim_info:
                    total_time = anim_info['delay'] + anim_info['duration']
                    max_duration = max(max_duration, total_time)
            
            return max_duration
            
        except:
            return 0.0
    
    def optimize_animations(self, slide: Slide) -> bool:
        """Optimize animations for better performance"""
        try:
            # Remove redundant animations
            seen_shapes = set()
            
            for shape in slide.shapes:
                shape_id = id(shape)
                if shape_id in seen_shapes:
                    # Remove duplicate animations
                    if hasattr(shape, '_animation_data'):
                        delattr(shape, '_animation_data')
                else:
                    seen_shapes.add(shape_id)
            
            return True
            
        except Exception as e:
            print(f"Erreur lors de l'optimisation des animations: {str(e)}")
            return False
    
    def finalize_slide_animations(self, slide: Slide) -> bool:
        """Finalize all animations for a slide after all shapes are added"""
        try:
            # Just collect animation data, actual processing happens post-save
            animations = []
            for shape in slide.shapes:
                if hasattr(shape, '_animation_data'):
                    animations.append((shape, shape._animation_data))
            
            if animations:
                # Store for post-processing
                slide_index = getattr(slide, '_slide_index', 0)
                if not hasattr(slide, '_presentation_path'):
                    slide._pending_animations = animations
                
                print(f"Collected {len(animations)} animations for post-processing")
            
            return True
            
        except Exception as e:
            print(f"Erreur lors de la finalisation des animations: {str(e)}")
            return False
    
    def process_file_animations(self, file_path: str) -> bool:
        """Process animations after PowerPoint file is saved"""
        try:
            print(f"Processing animations for file: {file_path}")
            
            if not os.path.exists(file_path):
                print(f"File not found: {file_path}")
                return False
            
            # Create temporary working directory
            with tempfile.TemporaryDirectory() as temp_dir:
                # Extract PPTX
                with zipfile.ZipFile(file_path, 'r') as zip_ref:
                    zip_ref.extractall(temp_dir)
                
                # Check for pending animations
                if file_path in self.pending_animations:
                    animations_by_slide = self.pending_animations[file_path]
                    
                    for slide_num, animations in animations_by_slide.items():
                        slide_xml_path = os.path.join(temp_dir, f'ppt/slides/slide{slide_num}.xml')
                        
                        if os.path.exists(slide_xml_path):
                            self._inject_animations_to_slide_xml(slide_xml_path, animations)
                    
                    # Recreate PPTX with animations
                    self._recreate_pptx(temp_dir, file_path)
                    
                    # Clear pending animations
                    del self.pending_animations[file_path]
                    
                    print(f"✅ Successfully added animations to {file_path}")
                    return True
                else:
                    print("No pending animations found for this file")
                    return False
                    
        except Exception as e:
            print(f"Error processing file animations: {str(e)}")
            import traceback
            traceback.print_exc()
            return False
    
    def _inject_animations_to_slide_xml(self, slide_xml_path: str, animations: List[tuple]):
        """Inject animations into slide XML file"""
        try:
            # Read slide XML
            with open(slide_xml_path, 'r', encoding='utf-8') as f:
                xml_content = f.read()
            
            # Parse XML
            root = etree.fromstring(xml_content.encode('utf-8'))
            
            # Create timing structure
            timing_xml = self._build_timing_xml(animations)
            timing_element = etree.fromstring(timing_xml)
            
            # Find insertion point (before clrMapOvr or at end of sld)
            clr_map = root.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}clrMapOvr')
            if clr_map is not None:
                # Insert before clrMapOvr
                clr_map.getparent().insert(list(clr_map.getparent()).index(clr_map), timing_element)
            else:
                # Insert at end of slide
                root.append(timing_element)
            
            # Write back to file
            xml_str = etree.tostring(root, encoding='utf-8', xml_declaration=True, pretty_print=True)
            with open(slide_xml_path, 'wb') as f:
                f.write(xml_str)
            
            print(f"Injected {len(animations)} animations into {slide_xml_path}")
            
        except Exception as e:
            print(f"Error injecting animations: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def _recreate_pptx(self, temp_dir: str, output_path: str):
        """Recreate PPTX file from extracted directory"""
        try:
            # Create new zip file
            with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                # Walk through all files in temp directory
                for root, dirs, files in os.walk(temp_dir):
                    for file in files:
                        file_path = os.path.join(root, file)
                        # Calculate relative path
                        arcname = os.path.relpath(file_path, temp_dir)
                        zip_file.write(file_path, arcname)
            
            print(f"Recreated PPTX: {output_path}")
            
        except Exception as e:
            print(f"Error recreating PPTX: {str(e)}")
            raise
    
    def store_animation_for_file(self, file_path: str, slide_num: int, shape: BaseShape, animation: Animation):
        """Store animation data for post-processing"""
        try:
            if file_path not in self.pending_animations:
                self.pending_animations[file_path] = {}
            
            if slide_num not in self.pending_animations[file_path]:
                self.pending_animations[file_path][slide_num] = []
            
            # Get animation settings
            anim_settings = self.animation_map.get(animation.type, {
                'presetID': '1', 'presetClass': 'entrance', 'presetSubtype': '0'
            })
            
            anim_data = {
                'type': animation.type.value,
                'duration': animation.duration,
                'delay': animation.delay,
                'trigger': animation.trigger.value,
                'direction': animation.direction.value if animation.direction else None,
                'preset_id': anim_settings['presetID'],
                'preset_class': anim_settings['presetClass'],
                'preset_subtype': anim_settings['presetSubtype'],
                'shape_id': self._get_shape_id(shape)
            }
            
            self.pending_animations[file_path][slide_num].append((shape, anim_data))
            print(f"Stored animation for file {file_path}, slide {slide_num}, shape {anim_data['shape_id']}")
            
        except Exception as e:
            print(f"Error storing animation: {str(e)}")