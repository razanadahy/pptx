#!/usr/bin/env python3
"""
Debug specific PowerPoint file
"""
import sys
import os
import zipfile
import xml.etree.ElementTree as ET

def debug_specific_file():
    """Debug the specific animation file"""
    filepath = "storage/generated/37027e78-b437-4a91-adce-d77197ddfd80_Test_Animations.pptx"
    
    print(f"=== Debugging {filepath} ===")
    
    if not os.path.exists(filepath):
        print(f"❌ File not found: {filepath}")
        return
    
    try:
        with zipfile.ZipFile(filepath, 'r') as pptx_zip:
            # Read slide XML
            slide_xml = pptx_zip.read('ppt/slides/slide1.xml').decode('utf-8')
            
            print("📄 Full slide XML content (first 2000 chars):")
            print(slide_xml[:2000])
            print("\n" + "="*50)
            
            # Check for timing elements
            if 'timing' in slide_xml.lower():
                print("✅ Found 'timing' in XML")
                
                # Extract timing section
                timing_start = slide_xml.lower().find('<p:timing')
                if timing_start >= 0:
                    timing_end = slide_xml.find('</p:timing>', timing_start) + 11
                    timing_section = slide_xml[timing_start:timing_end]
                    print("\n🎬 Timing section:")
                    print(timing_section)
                else:
                    print("❌ No <p:timing> tag found")
            else:
                print("❌ No timing elements found in XML")
            
            # Check for shape IDs
            print("\n📐 Looking for shape IDs:")
            root = ET.fromstring(slide_xml)
            
            # Find all cNvPr elements (Common Non-Visual Properties)
            cnvpr_elements = root.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}cNvPr')
            print(f"Found {len(cnvpr_elements)} cNvPr elements:")
            
            for i, cnvpr in enumerate(cnvpr_elements):
                shape_id = cnvpr.get('id', 'unknown')
                shape_name = cnvpr.get('name', 'unnamed')
                print(f"  Shape {i+1}: ID={shape_id}, Name={shape_name}")
            
    except Exception as e:
        print(f"❌ Error: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    debug_specific_file()