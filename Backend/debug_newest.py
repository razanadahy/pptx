#!/usr/bin/env python3
"""
Debug newest generated file
"""
import os
import zipfile

def debug_newest():
    """Debug the newest animation file"""
    filepath = "storage/generated/3fdac8ff-915e-44d0-aedd-db1dde5947ec_Test_Animations.pptx"
    
    print(f"=== Debugging {filepath} ===")
    
    if not os.path.exists(filepath):
        print(f"❌ File not found: {filepath}")
        return
    
    try:
        with zipfile.ZipFile(filepath, 'r') as pptx_zip:
            # Read slide XML
            slide_xml = pptx_zip.read('ppt/slides/slide1.xml').decode('utf-8')
            
            # Look for timing
            timing_found = '<p:timing' in slide_xml
            print(f"🎬 Timing found: {timing_found}")
            
            if timing_found:
                # Find timing section
                start_idx = slide_xml.find('<p:timing')
                end_idx = slide_xml.find('</p:timing>')
                if start_idx >= 0 and end_idx >= 0:
                    timing_section = slide_xml[start_idx:end_idx+11]
                    print(f"\n✅ TIMING SECTION FOUND!")
                    print("=" * 60)
                    print(timing_section)
                    print("=" * 60)
                else:
                    print("❌ Timing tags incomplete")
            
            # Check for animation sequences
            seq_count = slide_xml.count('<p:seq')
            animEffect_count = slide_xml.count('animEffect')
            spTgt_count = slide_xml.count('spTgt')
            
            print(f"\n📊 Animation elements:")
            print(f"  - Sequences (<p:seq): {seq_count}")
            print(f"  - Effects (animEffect): {animEffect_count}")
            print(f"  - Targets (spTgt): {spTgt_count}")
            
            if seq_count > 0 and animEffect_count > 0 and spTgt_count > 0:
                print("\n🎉 SUCCESS! Animations are properly embedded!")
                print("✅ The PowerPoint file now contains working animations!")
            elif timing_found:
                print("\n⚠️ PARTIAL: Timing structure exists but incomplete")
            else:
                print("\n❌ FAILED: No animations found")
                
    except Exception as e:
        print(f"❌ Error: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    debug_newest()