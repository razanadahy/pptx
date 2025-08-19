#!/usr/bin/env python3
"""
Convertisseur PowerPoint vers JSON
Analyse un fichier .pptx et génère notre format JSON
"""
import sys
import os
sys.path.append('.')

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.enum.text import PP_ALIGN
    from pptx.dml.color import RGBColor
    import json
    import argparse
    from pathlib import Path
except ImportError as e:
    print(f"❌ Erreur d'import: {e}")
    print("Installez d'abord les dépendances: pip install python-pptx")
    sys.exit(1)

class PowerPointToJsonConverter:
    def __init__(self):
        self.shape_type_mapping = {
            MSO_SHAPE_TYPE.AUTO_SHAPE: "rectangle",
            MSO_SHAPE_TYPE.TEXT_BOX: "textbox", 
            MSO_SHAPE_TYPE.PICTURE: "image",
            MSO_SHAPE_TYPE.PLACEHOLDER: "placeholder",
            MSO_SHAPE_TYPE.LINE: "line",
            MSO_SHAPE_TYPE.CONNECTOR: "line",
            MSO_SHAPE_TYPE.FREEFORM: "shape",
            MSO_SHAPE_TYPE.GROUP: "group"
        }
        
        self.alignment_mapping = {
            PP_ALIGN.LEFT: "left",
            PP_ALIGN.CENTER: "center", 
            PP_ALIGN.RIGHT: "right",
            PP_ALIGN.JUSTIFY: "justify"
        }

    def inches_to_inches(self, emu_value):
        """Convert EMU (English Metric Units) to inches"""
        try:
            return round(emu_value / 914400, 2)  # 914400 EMU = 1 inch
        except:
            return 0.0

    def extract_color(self, color_format):
        """Extract RGB color from PowerPoint color format"""
        try:
            if hasattr(color_format, 'rgb'):
                rgb = color_format.rgb
                return {"r": rgb[0], "g": rgb[1], "b": rgb[2]}
        except:
            pass
        return {"r": 0, "g": 0, "b": 0}

    def extract_font_info(self, font):
        """Extract font information"""
        try:
            font_info = {
                "name": getattr(font, 'name', 'Arial') or 'Arial',
                "size": int(getattr(font, 'size', 12).pt) if hasattr(getattr(font, 'size', None), 'pt') else 12,
                "bold": getattr(font, 'bold', False) or False,
                "italic": getattr(font, 'italic', False) or False,
                "underline": getattr(font, 'underline', False) or False,
                "color": self.extract_color(font.color) if hasattr(font, 'color') else {"r": 0, "g": 0, "b": 0}
            }
            return font_info
        except Exception as e:
            print(f"⚠️ Erreur extraction font: {e}")
            return {
                "name": "Arial",
                "size": 12, 
                "bold": False,
                "italic": False,
                "underline": False,
                "color": {"r": 0, "g": 0, "b": 0}
            }

    def extract_text_element(self, shape):
        """Extract text element information"""
        try:
            if not shape.has_text_frame:
                return None
                
            text_frame = shape.text_frame
            if not text_frame.text.strip():
                return None
                
            # Position
            position = {
                "x": self.inches_to_inches(shape.left),
                "y": self.inches_to_inches(shape.top), 
                "width": self.inches_to_inches(shape.width),
                "height": self.inches_to_inches(shape.height)
            }
            
            # Font info from first paragraph/run
            font_info = {"name": "Arial", "size": 12, "bold": False, "italic": False, "underline": False, "color": {"r": 0, "g": 0, "b": 0}}
            alignment = "left"
            
            if text_frame.paragraphs:
                para = text_frame.paragraphs[0]
                if hasattr(para, 'alignment') and para.alignment:
                    alignment = self.alignment_mapping.get(para.alignment, "left")
                
                if para.runs:
                    run = para.runs[0]
                    if hasattr(run, 'font'):
                        font_info = self.extract_font_info(run.font)
            
            text_element = {
                "content": text_frame.text,
                "position": position,
                "font": font_info,
                "alignment": alignment
            }
            
            return text_element
            
        except Exception as e:
            print(f"⚠️ Erreur extraction texte: {e}")
            return None

    def extract_shape_element(self, shape):
        """Extract shape element information"""
        try:
            if shape.shape_type not in [MSO_SHAPE_TYPE.AUTO_SHAPE]:
                return None
                
            position = {
                "x": self.inches_to_inches(shape.left),
                "y": self.inches_to_inches(shape.top),
                "width": self.inches_to_inches(shape.width), 
                "height": self.inches_to_inches(shape.height)
            }
            
            shape_element = {
                "shape_type": "rectangle",  # Default, could be enhanced
                "position": position
            }
            
            # Fill color
            try:
                if hasattr(shape, 'fill') and shape.fill.type == 1:  # Solid fill
                    shape_element["fill_color"] = self.extract_color(shape.fill.fore_color)
            except:
                pass
                
            # Border
            try:
                if hasattr(shape, 'line') and shape.line.color:
                    shape_element["border_color"] = self.extract_color(shape.line.color)
                    if hasattr(shape.line, 'width') and shape.line.width:
                        shape_element["border_width"] = int(shape.line.width.pt)
            except:
                pass
                
            return shape_element
            
        except Exception as e:
            print(f"⚠️ Erreur extraction shape: {e}")
            return None

    def extract_image_element(self, shape):
        """Extract image element information"""
        try:
            if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
                return None
                
            position = {
                "x": self.inches_to_inches(shape.left),
                "y": self.inches_to_inches(shape.top),
                "width": self.inches_to_inches(shape.width),
                "height": self.inches_to_inches(shape.height)
            }
            
            image_element = {
                "file_path": "[IMAGE_PATH_PLACEHOLDER]",  # Cannot extract actual image
                "position": position
            }
            
            return image_element
            
        except Exception as e:
            print(f"⚠️ Erreur extraction image: {e}")
            return None

    def extract_slide_background(self, slide):
        """Extract slide background color if possible"""
        try:
            if hasattr(slide, 'background') and hasattr(slide.background, 'fill'):
                if slide.background.fill.type == 1:  # Solid fill
                    return self.extract_color(slide.background.fill.fore_color)
        except:
            pass
        return {"r": 243, "g": 240, "b": 230}  # Default beige

    def convert_slide(self, slide, slide_index):
        """Convert a single slide to JSON format"""
        try:
            slide_data = {
                "title": f"Slide {slide_index + 1}",
                "layout": "blank",
                "background_color": self.extract_slide_background(slide),
                "texts": [],
                "images": [],
                "shapes": [],
                "lines": []
            }
            
            # Extract title if title placeholder exists
            try:
                if hasattr(slide, 'shapes') and slide.shapes.title:
                    if slide.shapes.title.text.strip():
                        slide_data["title"] = slide.shapes.title.text
            except:
                pass
            
            # Process all shapes
            for shape in slide.shapes:
                try:
                    shape_type = shape.shape_type
                    
                    # Text elements
                    if shape.has_text_frame and shape.text_frame.text.strip():
                        text_elem = self.extract_text_element(shape)
                        if text_elem:
                            slide_data["texts"].append(text_elem)
                    
                    # Image elements  
                    elif shape_type == MSO_SHAPE_TYPE.PICTURE:
                        image_elem = self.extract_image_element(shape)
                        if image_elem:
                            slide_data["images"].append(image_elem)
                    
                    # Shape elements
                    elif shape_type in [MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.FREEFORM]:
                        shape_elem = self.extract_shape_element(shape)
                        if shape_elem:
                            slide_data["shapes"].append(shape_elem)
                    
                    # Line/Connector elements
                    elif shape_type in [MSO_SHAPE_TYPE.LINE, MSO_SHAPE_TYPE.CONNECTOR]:
                        # Could add line extraction here
                        pass
                        
                except Exception as e:
                    print(f"⚠️ Erreur traitement shape: {e}")
                    continue
            
            return slide_data
            
        except Exception as e:
            print(f"❌ Erreur conversion slide {slide_index}: {e}")
            return None

    def convert_presentation(self, pptx_path):
        """Convert entire PowerPoint presentation to JSON"""
        try:
            print(f"📖 Lecture du fichier: {pptx_path}")
            prs = Presentation(pptx_path)
            
            # Extract presentation metadata
            json_data = {
                "title": "Presentation convertie",
                "author": "Convertisseur PowerPoint",
                "company": "Claude Code",
                "slides": []
            }
            
            # Try to extract metadata
            try:
                if hasattr(prs, 'core_properties'):
                    if prs.core_properties.title:
                        json_data["title"] = prs.core_properties.title
                    if prs.core_properties.author:
                        json_data["author"] = prs.core_properties.author
                    if prs.core_properties.subject:
                        json_data["company"] = prs.core_properties.subject
            except:
                pass
            
            print(f"📄 Traitement de {len(prs.slides)} slides...")
            
            # Convert each slide
            for i, slide in enumerate(prs.slides):
                print(f"   Slide {i+1}/{len(prs.slides)}...")
                slide_data = self.convert_slide(slide, i)
                if slide_data:
                    json_data["slides"].append(slide_data)
            
            print(f"✅ Conversion terminée: {len(json_data['slides'])} slides converties")
            return json_data
            
        except Exception as e:
            print(f"❌ Erreur conversion présentation: {e}")
            import traceback
            traceback.print_exc()
            return None

def main():
    parser = argparse.ArgumentParser(description='Convertit un fichier PowerPoint en JSON')
    parser.add_argument('input_file', help='Fichier PowerPoint (.pptx) à convertir')
    parser.add_argument('-o', '--output', help='Fichier JSON de sortie (optionnel)')
    
    args = parser.parse_args()
    
    # Vérifier que le fichier existe
    input_path = Path(args.input_file)
    if not input_path.exists():
        print(f"❌ Fichier non trouvé: {input_path}")
        return 1
    
    if not input_path.suffix.lower() == '.pptx':
        print(f"❌ Le fichier doit avoir l'extension .pptx")
        return 1
    
    # Nom du fichier de sortie
    if args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.with_suffix('.json')
    
    print(f"🚀 Conversion PowerPoint vers JSON")
    print(f"📁 Entrée: {input_path}")
    print(f"📁 Sortie: {output_path}")
    print("="*50)
    
    # Conversion
    converter = PowerPointToJsonConverter()
    json_data = converter.convert_presentation(str(input_path))
    
    if json_data:
        # Sauvegarder le JSON
        try:
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(json_data, f, indent=2, ensure_ascii=False)
            
            print("="*50)
            print(f"✅ Conversion réussie!")
            print(f"📊 Statistiques:")
            print(f"   - Slides: {len(json_data['slides'])}")
            print(f"   - Textes: {sum(len(s.get('texts', [])) for s in json_data['slides'])}")
            print(f"   - Images: {sum(len(s.get('images', [])) for s in json_data['slides'])}")
            print(f"   - Formes: {sum(len(s.get('shapes', [])) for s in json_data['slides'])}")
            print(f"📁 Fichier sauvé: {output_path}")
            
            return 0
            
        except Exception as e:
            print(f"❌ Erreur sauvegarde: {e}")
            return 1
    else:
        print("❌ Échec de la conversion")
        return 1

if __name__ == "__main__":
    sys.exit(main())