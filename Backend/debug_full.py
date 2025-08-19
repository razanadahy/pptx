#!/usr/bin/env python3
"""
Debug full PowerPoint file
"""
import sys
import os
import zipfile

def debug_full_file():
    """Debug the full animation file"""
    filepath = "storage/generated/37027e78-b437-4a91-adce-d77197ddfd80_Test_Animations.pptx"
    
    print(f"=== Debugging {filepath} ===")
    
    if not os.path.exists(filepath):
        print(f"❌ File not found: {filepath}")
        return
    
    try:
        with zipfile.ZipFile(filepath, 'r') as pptx_zip:
            # Read slide XML
            slide_xml = pptx_zip.read('ppt/slides/slide1.xml').decode('utf-8')
            
            print(f"📄 Slide XML length: {len(slide_xml)} characters")
            
            # Look for timing
            timing_found = 'timing' in slide_xml.lower()
            print(f"🎬 Timing found: {timing_found}")
            
            if timing_found:
                # Find timing section
                start_idx = slide_xml.lower().find('<p:timing')
                end_idx = slide_xml.find('</p:timing>')
                if start_idx >= 0 and end_idx >= 0:
                    timing_section = slide_xml[start_idx:end_idx+11]
                    print(f"\n🎬 Timing section ({len(timing_section)} chars):")
                    print(timing_section)
            
            # Check what's at the end of the XML
            print(f"\n📝 Last 500 characters of XML:")
            print(slide_xml[-500:])
            
            # Count shapes
            shape_count = slide_xml.count('<p:sp>')
            print(f"\n📐 Shape count: {shape_count}")
            
            # Look for cNvPr with better method
            cnvpr_count = slide_xml.count('cNvPr')
            print(f"🔍 cNvPr count: {cnvpr_count}")
            
            # Search for specific IDs
            import re
            id_matches = re.findall(r'id="(\d+)"', slide_xml)
            print(f"🆔 Found IDs: {id_matches}")
            
    except Exception as e:
        print(f"❌ Error: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    debug_full_file()