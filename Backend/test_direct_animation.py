#!/usr/bin/env python3
"""
Test direct animation functionality
"""
import sys
import os
sys.path.append('.')

# Mock dependencies
class MockShape:
    def __init__(self, shape_id="test_shape"):
        self.shape_id = shape_id
        self.left = 1000
        self.top = 2000

class MockAnimation:
    def __init__(self):
        self.type = type("AnimationType", (), {"value": "fade_in"})()
        self.duration = 2.0
        self.delay = 0.5
        self.trigger = type("AnimationTrigger", (), {"value": "on_click"})()
        self.direction = type("AnimationDirection", (), {"value": "left"})()

def test_animation_storage():
    """Test animation storage functionality"""
    print("=== Testing Animation Storage ===")
    
    try:
        # Import animation service
        from app.services.animation_service import AnimationService
        
        # Create service
        anim_service = AnimationService()
        print("✅ Animation service created")
        
        # Test file path and shape
        test_file = "test_presentation.pptx"
        test_shape = MockShape("shape_123")
        test_animation = MockAnimation()
        
        # Store animation
        anim_service.store_animation_for_file(test_file, 1, test_shape, test_animation)
        print("✅ Animation stored")
        
        # Check pending animations
        print(f"Pending animations: {anim_service.pending_animations}")
        
        if test_file in anim_service.pending_animations:
            slide_animations = anim_service.pending_animations[test_file]
            print(f"✅ Found animations for file: {len(slide_animations)} slides")
            
            for slide_num, animations in slide_animations.items():
                print(f"  Slide {slide_num}: {len(animations)} animations")
                for i, (shape, anim_data) in enumerate(animations):
                    print(f"    Animation {i+1}: {anim_data}")
        else:
            print("❌ No animations found for test file")
        
        # Test XML building
        if test_file in anim_service.pending_animations:
            animations = anim_service.pending_animations[test_file][1]  # Slide 1
            timing_xml = anim_service._build_timing_xml(animations)
            print(f"\n📄 Generated timing XML:")
            print(timing_xml[:500] + "..." if len(timing_xml) > 500 else timing_xml)
        
        print("\n✅ Animation storage test completed")
        return True
        
    except Exception as e:
        print(f"❌ Animation storage test failed: {str(e)}")
        import traceback
        traceback.print_exc()
        return False

def main():
    """Run animation tests"""
    print("🚀 Direct Animation Testing")
    print("=" * 50)
    
    success = test_animation_storage()
    
    print("\n" + "=" * 50)
    if success:
        print("✅ All tests passed!")
    else:
        print("❌ Some tests failed!")
    
    return 0 if success else 1

if __name__ == "__main__":
    sys.exit(main())