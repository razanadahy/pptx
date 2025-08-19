"""
Utility functions for python-pptx operations
"""
from pptx.enum.shapes import MSO_SHAPE
from typing import Dict, List
import logging

logger = logging.getLogger(__name__)


def get_available_shapes() -> Dict[str, int]:
    """Get all available MSO_SHAPE constants"""
    available_shapes = {}
    for attr_name in dir(MSO_SHAPE):
        if not attr_name.startswith('_'):
            try:
                attr_value = getattr(MSO_SHAPE, attr_name)
                if isinstance(attr_value, int):
                    available_shapes[attr_name] = attr_value
            except:
                continue
    return available_shapes


def validate_shape_support() -> Dict[str, bool]:
    """Validate which shapes are supported by the current python-pptx version"""
    available = get_available_shapes()
    
    required_shapes = {
        'RECTANGLE': 'RECTANGLE',
        'OVAL': 'OVAL', 
        'ISOSCELES_TRIANGLE': 'ISOSCELES_TRIANGLE',
        'RIGHT_ARROW': 'RIGHT_ARROW',
        'STAR_5_POINT': 'STAR_5_POINT',
        'REGULAR_PENTAGON': 'REGULAR_PENTAGON',
        'HEXAGON': 'HEXAGON',
        'DIAMOND': 'DIAMOND',
        'ROUNDED_RECTANGLE': 'ROUNDED_RECTANGLE'
    }
    
    support_status = {}
    for shape_name, mso_name in required_shapes.items():
        support_status[shape_name] = mso_name in available
        if not support_status[shape_name]:
            logger.warning(f"Shape {shape_name} ({mso_name}) not available in current python-pptx version")
    
    return support_status


def get_fallback_shape_map() -> Dict[str, str]:
    """Get a safe shape mapping with fallbacks for unsupported shapes"""
    available = get_available_shapes()
    
    shape_map = {}
    
    # Basic shapes (should always be available)
    if 'RECTANGLE' in available:
        shape_map['rectangle'] = 'RECTANGLE'
    if 'OVAL' in available:
        shape_map['circle'] = 'OVAL'
        shape_map['oval'] = 'OVAL'
    
    # Try advanced shapes with fallbacks
    shape_map['triangle'] = 'ISOSCELES_TRIANGLE' if 'ISOSCELES_TRIANGLE' in available else 'RECTANGLE'
    shape_map['arrow'] = 'RIGHT_ARROW' if 'RIGHT_ARROW' in available else 'RECTANGLE'
    shape_map['star'] = 'STAR_5_POINT' if 'STAR_5_POINT' in available else 'RECTANGLE'
    shape_map['pentagon'] = 'REGULAR_PENTAGON' if 'REGULAR_PENTAGON' in available else 'OVAL'
    shape_map['hexagon'] = 'HEXAGON' if 'HEXAGON' in available else 'OVAL'
    shape_map['diamond'] = 'DIAMOND' if 'DIAMOND' in available else 'RECTANGLE'
    shape_map['rounded_rectangle'] = 'ROUNDED_RECTANGLE' if 'ROUNDED_RECTANGLE' in available else 'RECTANGLE'
    
    return shape_map


def log_shape_compatibility():
    """Log shape compatibility information"""
    available = get_available_shapes()
    logger.info(f"Found {len(available)} available shapes in python-pptx")
    
    support_status = validate_shape_support()
    supported_count = sum(1 for supported in support_status.values() if supported)
    
    logger.info(f"Shape support: {supported_count}/{len(support_status)} shapes supported")
    
    for shape_name, supported in support_status.items():
        status = "✓" if supported else "✗"
        logger.debug(f"  {status} {shape_name}")


# Initialize on import
if __name__ != "__main__":
    try:
        log_shape_compatibility()
    except Exception as e:
        logger.error(f"Error checking shape compatibility: {e}")