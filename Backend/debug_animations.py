#!/usr/bin/env python3
"""
Debug animations in PowerPoint files
"""
import sys
import os
import zipfile
import xml.etree.ElementTree as ET

def debug_pptx_animations(filepath):
    """Debug animations in a PPTX file"""
    print(f"=== Debugging animations in {filepath} ===")
    
    if not os.path.exists(filepath):
        print(f"❌ File not found: {filepath}")
        return
    
    try:
        with zipfile.ZipFile(filepath, 'r') as pptx_zip:
            # List all files in PPTX
            print("📁 PPTX Contents:")
            for file_info in pptx_zip.filelist[:10]:  # Show first 10 files
                print(f"  - {file_info.filename}")
            
            # Check for slide files
            slide_files = [f for f in pptx_zip.namelist() if f.startswith('ppt/slides/slide')]
            print(f"\n📄 Found {len(slide_files)} slide files:")
            
            for slide_file in slide_files:
                print(f"\n--- Analyzing {slide_file} ---")
                
                try:
                    # Read slide XML
                    slide_xml = pptx_zip.read(slide_file).decode('utf-8')
                    root = ET.fromstring(slide_xml)
                    
                    # Look for timing elements
                    timing_elements = root.findall('.//{http://schemas.openxmlformats.org/presentationml/2006/main}timing')
                    print(f"🎬 Timing elements found: {len(timing_elements)}")
                    
                    if timing_elements:
                        for i, timing in enumerate(timing_elements):
                            print(f"  Timing {i+1}:")
                            # Look for animation sequences
                            sequences = timing.findall('.//{http://schemas.openxmlformats.org/presentationml/2006/main}seq')
                            print(f"    - Sequences: {len(sequences)}")
                            
                            for j, seq in enumerate(sequences):
                                attrs = seq.attrib
                                print(f"    - Sequence {j+1} attributes: {attrs}")
                    
                    # Look for shapes with animations
                    shapes = root.findall('.//{http://schemas.openxmlformats.org/presentationml/2006/main}sp')
                    print(f"📐 Shapes found: {len(shapes)}")
                    
                    # Check if slide XML contains timing structure
                    if 'timing' in slide_xml:
                        print("✅ Slide contains timing XML")
                    else:
                        print("❌ No timing XML found in slide")
                    
                    # Show a snippet of the XML
                    print("📝 XML snippet:")
                    lines = slide_xml.split('\n')[:5]
                    for line in lines:
                        print(f"    {line[:100]}...")
                
                except Exception as e:
                    print(f"❌ Error reading slide {slide_file}: {str(e)}")
    
    except Exception as e:
        print(f"❌ Error opening PPTX file: {str(e)}")

def main():
    """Main function"""
    print("🔍 PowerPoint Animation Debugger")
    print("=" * 50)
    
    # Look for generated PowerPoint files
    generated_dir = "storage/generated"
    if os.path.exists(generated_dir):
        pptx_files = [f for f in os.listdir(generated_dir) if f.endswith('.pptx')]
        if pptx_files:
            print(f"Found {len(pptx_files)} PPTX files in {generated_dir}:")
            for pptx_file in pptx_files[:3]:  # Check first 3 files
                print(f"\n🎯 Debugging: {pptx_file}")
                filepath = os.path.join(generated_dir, pptx_file)
                debug_pptx_animations(filepath)
        else:
            print("❌ No PPTX files found in generated directory")
    else:
        print("❌ Generated directory not found")
        print("Please create a PowerPoint file first using the API")

if __name__ == "__main__":
    main()