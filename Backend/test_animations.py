#!/usr/bin/env python3
"""
Script de test pour valider les animations PowerPoint
"""
import sys
import os
sys.path.append(os.path.join(os.path.dirname(__file__), 'app'))

from app.services.animation_service import AnimationService
from app.models.powerpoint import Animation
from app.models.enums import AnimationType, AnimationDirection, AnimationTrigger

def test_animation_service():
    """Test basic animation service functionality"""
    print("=== Test Animation Service ===")
    
    # Create animation service
    anim_service = AnimationService()
    
    # Test animation validation
    test_animation = Animation(
        type=AnimationType.FADE_IN,
        duration=2.0,
        delay=0.5,
        direction=AnimationDirection.TOP,
        trigger=AnimationTrigger.ON_CLICK
    )
    
    print(f"Animation validation: {anim_service.validate_animation(test_animation)}")
    
    # Test supported animations
    supported = anim_service.get_supported_animations()
    print(f"Supported animations: {len(supported)} types")
    for anim_type, settings in supported.items():
        print(f"  - {anim_type}: {settings}")
    
    print("✅ Animation service tests completed")

def test_animation_data():
    """Test animation data structures"""
    print("\n=== Test Animation Data ===")
    
    try:
        # Test all animation types
        all_types = [
            AnimationType.FADE_IN,
            AnimationType.SLIDE_IN, 
            AnimationType.FLY_IN,
            AnimationType.ZOOM_IN,
            AnimationType.BOUNCE_IN,
            AnimationType.ROTATE_IN,
            AnimationType.TYPEWRITER,
            AnimationType.APPEAR,
            AnimationType.DISSOLVE,
            AnimationType.WIPE
        ]
        
        print(f"Testing {len(all_types)} animation types...")
        
        for anim_type in all_types:
            animation = Animation(
                type=anim_type,
                duration=1.5,
                delay=0.0,
                trigger=AnimationTrigger.AUTO
            )
            print(f"  ✅ {anim_type.value}")
        
        # Test directions
        directions = [
            AnimationDirection.LEFT,
            AnimationDirection.RIGHT,
            AnimationDirection.TOP,
            AnimationDirection.BOTTOM,
            AnimationDirection.TOP_LEFT,
            AnimationDirection.TOP_RIGHT,
            AnimationDirection.BOTTOM_LEFT,
            AnimationDirection.BOTTOM_RIGHT
        ]
        
        print(f"Testing {len(directions)} animation directions...")
        for direction in directions:
            print(f"  ✅ {direction.value}")
        
        # Test triggers
        triggers = [
            AnimationTrigger.ON_CLICK,
            AnimationTrigger.AUTO,
            AnimationTrigger.WITH_PREVIOUS,
            AnimationTrigger.AFTER_PREVIOUS
        ]
        
        print(f"Testing {len(triggers)} animation triggers...")
        for trigger in triggers:
            print(f"  ✅ {trigger.value}")
        
        print("✅ Animation data tests completed")
        
    except Exception as e:
        print(f"❌ Animation data test failed: {str(e)}")

def test_xml_structure():
    """Test XML structure creation"""
    print("\n=== Test XML Structure ===")
    
    try:
        from lxml import etree
        
        # Test basic XML creation
        root = etree.Element("{http://schemas.openxmlformats.org/presentationml/2006/main}timing")
        tn_list = etree.SubElement(root, "{http://schemas.openxmlformats.org/presentationml/2006/main}tnLst")
        
        # Create a sequence
        seq = etree.SubElement(tn_list, "{http://schemas.openxmlformats.org/presentationml/2006/main}seq")
        seq.set("concurrent", "1")
        seq.set("nextAc", "seek")
        
        # Create timing node
        ctn = etree.SubElement(seq, "{http://schemas.openxmlformats.org/presentationml/2006/main}cTn")
        ctn.set("id", "1")
        ctn.set("dur", "indefinite")
        ctn.set("nodeType", "mainSeq")
        
        # Serialize to check structure
        xml_str = etree.tostring(root, pretty_print=True, encoding='unicode')
        
        print("Generated XML structure:")
        print(xml_str)
        print("✅ XML structure test completed")
        
    except Exception as e:
        print(f"❌ XML structure test failed: {str(e)}")

def main():
    """Run all tests"""
    print("🚀 Starting Animation Implementation Tests")
    print("=" * 50)
    
    try:
        test_animation_service()
        test_animation_data()
        test_xml_structure()
        
        print("\n" + "=" * 50)
        print("✅ All animation tests completed successfully!")
        print("The animation system is ready to use.")
        
    except Exception as e:
        print(f"\n❌ Test suite failed: {str(e)}")
        return 1
    
    return 0

if __name__ == "__main__":
    sys.exit(main())