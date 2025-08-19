from pydantic import BaseModel, Field, validator
from typing import List, Optional, Dict, Union
from datetime import datetime
import base64
import re

from .enums import (
    AnimationType, AnimationDirection, AnimationTrigger,
    ShapeType, SlideLayout, TextAlignment, LineStyle,
    SlideTransition, FontFamily, ImageFormat, PresentationTheme
)


class Position(BaseModel):
    x: float = Field(..., description="Position horizontale en inches", ge=0)
    y: float = Field(..., description="Position verticale en inches", ge=0)
    width: float = Field(..., description="Largeur en inches", gt=0)
    height: float = Field(..., description="Hauteur en inches", gt=0)
    
    @validator('width', 'height')
    def validate_dimensions(cls, v):
        if v <= 0:
            raise ValueError("Les dimensions doivent être positives")
        if v > 20:  # Max 20 inches
            raise ValueError("Les dimensions ne peuvent pas dépasser 20 inches")
        return v


class Color(BaseModel):
    r: int = Field(..., ge=0, le=255, description="Composante rouge")
    g: int = Field(..., ge=0, le=255, description="Composante verte")
    b: int = Field(..., ge=0, le=255, description="Composante bleue")
    alpha: float = Field(default=1.0, ge=0.0, le=1.0, description="Transparence")
    
    def to_hex(self) -> str:
        return f"#{self.r:02x}{self.g:02x}{self.b:02x}"
    
    def to_rgb_tuple(self) -> tuple:
        return (self.r, self.g, self.b)


class Font(BaseModel):
    name: str = Field(default="Arial", description="Nom de la police")
    size: int = Field(default=12, ge=8, le=72, description="Taille de la police")
    bold: bool = Field(default=False, description="Texte en gras")
    italic: bool = Field(default=False, description="Texte en italique")
    underline: bool = Field(default=False, description="Texte souligné")
    color: Color = Field(default_factory=lambda: Color(r=0, g=0, b=0))
    
    @validator('name')
    def validate_font_name(cls, v):
        if not v.strip():
            raise ValueError("Le nom de la police ne peut pas être vide")
        return v.strip()


class Animation(BaseModel):
    type: AnimationType = Field(..., description="Type d'animation")
    duration: float = Field(default=1.0, ge=0.1, le=10.0, description="Durée en secondes")
    delay: float = Field(default=0.0, ge=0.0, le=60.0, description="Délai en secondes")
    direction: Optional[AnimationDirection] = Field(default=None, description="Direction de l'animation")
    trigger: AnimationTrigger = Field(default=AnimationTrigger.ON_CLICK, description="Déclencheur")
    
    @validator('duration')
    def validate_duration(cls, v):
        if v < 0.1:
            raise ValueError("La durée doit être d'au moins 0.1 seconde")
        return v


class TextElement(BaseModel):
    content: str = Field(..., description="Contenu du texte")
    position: Position = Field(..., description="Position et dimensions")
    font: Font = Field(default_factory=Font, description="Police du texte")
    alignment: TextAlignment = Field(default=TextAlignment.LEFT, description="Alignement du texte")
    animation: Optional[Animation] = Field(default=None, description="Animation du texte")
    background_color: Optional[Color] = Field(default=None, description="Couleur de fond")
    border_color: Optional[Color] = Field(default=None, description="Couleur de bordure")
    border_width: float = Field(default=0.0, ge=0.0, description="Épaisseur de bordure")
    line_spacing: float = Field(default=1.0, ge=0.5, le=3.0, description="Espacement des lignes")
    margin: float = Field(default=0.1, ge=0.0, description="Marge interne")
    
    @validator('content')
    def validate_content(cls, v):
        if not v.strip():
            raise ValueError("Le contenu du texte ne peut pas être vide")
        if len(v) > 10000:
            raise ValueError("Le contenu du texte ne peut pas dépasser 10000 caractères")
        return v


class ImageElement(BaseModel):
    file_path: Optional[str] = Field(default=None, description="Chemin vers le fichier image")
    base64_data: Optional[str] = Field(default=None, description="Données image en base64")
    position: Position = Field(..., description="Position et dimensions")
    animation: Optional[Animation] = Field(default=None, description="Animation de l'image")
    border_color: Optional[Color] = Field(default=None, description="Couleur de bordure")
    border_width: float = Field(default=0.0, ge=0.0, description="Épaisseur de bordure")
    rotation: float = Field(default=0.0, ge=-360.0, le=360.0, description="Rotation en degrés")
    crop_box: Optional[Dict[str, float]] = Field(default=None, description="Zone de recadrage")
    alt_text: str = Field(default="", description="Texte alternatif")
    
    @validator('base64_data')
    def validate_base64(cls, v):
        if v is not None:
            try:
                # Remove data URL prefix if present
                if v.startswith('data:'):
                    v = v.split(',', 1)[1]
                
                # Validate base64
                base64.b64decode(v)
            except Exception:
                raise ValueError("Données base64 invalides")
        return v
    
    def __init__(self, **data):
        super().__init__(**data)
        if not self.file_path and not self.base64_data:
            raise ValueError("Soit file_path soit base64_data doit être fourni")


class ShapeElement(BaseModel):
    shape_type: ShapeType = Field(..., description="Type de forme")
    position: Position = Field(..., description="Position et dimensions")
    fill_color: Optional[Color] = Field(default=None, description="Couleur de remplissage")
    border_color: Optional[Color] = Field(default=None, description="Couleur de bordure")
    border_width: float = Field(default=1.0, ge=0.0, description="Épaisseur de bordure")
    animation: Optional[Animation] = Field(default=None, description="Animation de la forme")
    rotation: float = Field(default=0.0, ge=-360.0, le=360.0, description="Rotation en degrés")
    shadow: bool = Field(default=False, description="Ombre portée")
    gradient: Optional[Dict[str, Color]] = Field(default=None, description="Dégradé")
    text_content: Optional[str] = Field(default=None, description="Texte dans la forme")
    text_font: Optional[Font] = Field(default=None, description="Police du texte dans la forme")


class LineElement(BaseModel):
    start_x: float = Field(..., description="Position X de début")
    start_y: float = Field(..., description="Position Y de début")
    end_x: float = Field(..., description="Position X de fin")
    end_y: float = Field(..., description="Position Y de fin")
    color: Color = Field(..., description="Couleur de la ligne")
    width: float = Field(default=1.0, ge=0.1, le=10.0, description="Épaisseur de la ligne")
    style: LineStyle = Field(default=LineStyle.SOLID, description="Style de ligne")
    animation: Optional[Animation] = Field(default=None, description="Animation de la ligne")
    arrow_start: bool = Field(default=False, description="Flèche au début")
    arrow_end: bool = Field(default=False, description="Flèche à la fin")


class SlideData(BaseModel):
    title: Optional[str] = Field(default=None, description="Titre de la slide")
    layout: SlideLayout = Field(default=SlideLayout.BLANK, description="Layout de la slide")
    background_color: Optional[Color] = Field(default=None, description="Couleur de fond")
    background_image: Optional[str] = Field(default=None, description="Image de fond")
    texts: List[TextElement] = Field(default_factory=list, description="Éléments texte")
    images: List[ImageElement] = Field(default_factory=list, description="Éléments image")
    shapes: List[ShapeElement] = Field(default_factory=list, description="Éléments forme")
    lines: List[LineElement] = Field(default_factory=list, description="Éléments ligne")
    transition: Optional[SlideTransition] = Field(default=None, description="Transition")
    transition_duration: float = Field(default=1.0, ge=0.1, le=5.0, description="Durée de transition")
    notes: str = Field(default="", description="Notes de la slide")
    
    @validator('texts', 'images', 'shapes', 'lines')
    def validate_element_count(cls, v):
        if len(v) > 50:
            raise ValueError("Maximum 50 éléments par slide")
        return v


class PowerPointRequest(BaseModel):
    title: str = Field(..., description="Titre de la présentation")
    slides: List[SlideData] = Field(..., description="Slides de la présentation")
    template_id: Optional[str] = Field(default=None, description="ID du template")
    theme_colors: Optional[Dict[str, Color]] = Field(default=None, description="Couleurs du thème")
    master_font: Optional[Font] = Field(default=None, description="Police par défaut")
    theme: PresentationTheme = Field(default=PresentationTheme.OFFICE, description="Thème")
    author: str = Field(default="PowerPoint Generator", description="Auteur")
    company: str = Field(default="", description="Entreprise")
    
    @validator('title')
    def validate_title(cls, v):
        if not v.strip():
            raise ValueError("Le titre ne peut pas être vide")
        if len(v) > 255:
            raise ValueError("Le titre ne peut pas dépasser 255 caractères")
        return v.strip()
    
    @validator('slides')
    def validate_slides_count(cls, v):
        if len(v) == 0:
            raise ValueError("Au moins une slide est requise")
        if len(v) > 100:
            raise ValueError("Maximum 100 slides par présentation")
        return v


class TextModification(BaseModel):
    slide_index: int = Field(..., ge=0, description="Index de la slide")
    text_placeholder_index: Optional[int] = Field(default=None, description="Index du placeholder")
    search_text: Optional[str] = Field(default=None, description="Texte à rechercher")
    new_text: str = Field(..., description="Nouveau texte")
    preserve_formatting: bool = Field(default=True, description="Préserver le formatage")
    match_case: bool = Field(default=False, description="Respecter la casse")
    whole_word: bool = Field(default=False, description="Mot entier uniquement")
    
    @validator('new_text')
    def validate_new_text(cls, v):
        if len(v) > 10000:
            raise ValueError("Le nouveau texte ne peut pas dépasser 10000 caractères")
        return v


class PowerPointModifyRequest(BaseModel):
    text_modifications: List[TextModification] = Field(default_factory=list)
    add_elements: Optional[Dict[int, SlideData]] = Field(default=None)
    slide_order: Optional[List[int]] = Field(default=None)
    remove_slides: Optional[List[int]] = Field(default=None)
    preserve_animations: bool = Field(default=True)
    preserve_formatting: bool = Field(default=True)


class PowerPointResponse(BaseModel):
    file_id: str = Field(..., description="ID unique du fichier")
    filename: str = Field(..., description="Nom du fichier")
    download_url: str = Field(..., description="URL de téléchargement")
    preview_images: List[str] = Field(default_factory=list, description="URLs des aperçus")
    slide_count: int = Field(..., description="Nombre de slides")
    file_size: int = Field(..., description="Taille du fichier en bytes")
    created_at: datetime = Field(default_factory=datetime.utcnow)
    expires_at: Optional[datetime] = Field(default=None)


class TemplateInfo(BaseModel):
    id: str = Field(..., description="ID du template")
    name: str = Field(..., description="Nom du template")
    description: str = Field(default="", description="Description")
    thumbnail_url: Optional[str] = Field(default=None, description="URL de l'aperçu")
    slide_count: int = Field(..., description="Nombre de slides")
    category: str = Field(default="general", description="Catégorie")
    tags: List[str] = Field(default_factory=list, description="Tags")
    created_at: datetime = Field(default_factory=datetime.utcnow)
    is_active: bool = Field(default=True, description="Template actif")


class GenerationHistory(BaseModel):
    id: str = Field(..., description="ID de l'historique")
    presentation_title: str = Field(..., description="Titre de la présentation")
    slide_count: int = Field(..., description="Nombre de slides")
    template_used: Optional[str] = Field(default=None, description="Template utilisé")
    file_size: int = Field(..., description="Taille du fichier")
    created_at: datetime = Field(default_factory=datetime.utcnow)
    file_path: str = Field(..., description="Chemin du fichier")
    status: str = Field(default="completed", description="Statut")


class ErrorResponse(BaseModel):
    error: str = Field(..., description="Message d'erreur")
    details: Optional[str] = Field(default=None, description="Détails de l'erreur")
    code: int = Field(..., description="Code d'erreur")
    timestamp: datetime = Field(default_factory=datetime.utcnow)