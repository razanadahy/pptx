#!/usr/bin/env python3
"""
Debug latest generated file
"""
import os
import zipfile

def debug_latest():
    """Debug the latest animation file"""
    filepath = "storage/generated/147105da-1095-4d28-9020-089c958bbc58_Test_Animations.pptx"
    
    print(f"=== Debugging {filepath} ===")
    
    if not os.path.exists(filepath):
        print(f"❌ File not found: {filepath}")
        return
    
    try:
        with zipfile.ZipFile(filepath, 'r') as pptx_zip:
            # Read slide XML
            slide_xml = pptx_zip.read('ppt/slides/slide1.xml').decode('utf-8')
            
            # Look for timing
            timing_found = 'timing' in slide_xml.lower()
            print(f"🎬 Timing found: {timing_found}")
            
            if timing_found:
                # Find timing section
                start_idx = slide_xml.lower().find('<p:timing')
                end_idx = slide_xml.find('</p:timing>')
                if start_idx >= 0 and end_idx >= 0:
                    timing_section = slide_xml[start_idx:end_idx+11]
                    print(f"\n✅ Timing section found:")
                    print(timing_section)
                else:
                    print("❌ Timing tags incomplete")
            
            # Check for animation sequences
            seq_count = slide_xml.count('<p:seq')
            print(f"\n📊 Animation sequences: {seq_count}")
            
            # Check for animation effects
            effect_count = slide_xml.count('animEffect')
            print(f"🎭 Animation effects: {effect_count}")
            
            # Check for target elements
            target_count = slide_xml.count('spTgt')
            print(f"🎯 Target elements: {target_count}")
            
            if timing_found:
                print("\n🎉 SUCCESS! Animations are now in the PowerPoint file!")
            else:
                print("\n❌ FAILED: No animations found in PowerPoint file")
            
    except Exception as e:
        print(f"❌ Error: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    debug_latest()