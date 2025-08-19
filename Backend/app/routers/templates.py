from fastapi import APIRouter, Depends, HTTPException, File, UploadFile, Form, Query
from fastapi.responses import StreamingResponse
from sqlalchemy.orm import Session
from typing import Optional, List
import io

from ..models.database import get_db
from ..models.powerpoint import TemplateInfo
from ..services.template_service import TemplateService
from ..config import settings


router = APIRouter(prefix="/api/templates", tags=["Templates"])

template_service = TemplateService()


@router.get("/", response_model=List[TemplateInfo])
async def get_templates(
    category: Optional[str] = Query(None, description="Filtrer par catégorie"),
    tags: Optional[str] = Query(None, description="Filtrer par tags (séparés par virgules)"),
    search: Optional[str] = Query(None, description="Recherche par nom ou description"),
    db: Session = Depends(get_db)
):
    """
    Récupérer la liste des templates disponibles
    
    - **category**: Filtrer par catégorie (business, education, creative, etc.)
    - **tags**: Filtrer par tags, séparés par virgules
    - **search**: Recherche textuelle dans le nom et la description
    """
    try:
        # Parse tags
        tag_list = None
        if tags:
            tag_list = [tag.strip() for tag in tags.split(',') if tag.strip()]
        
        # Get templates
        if search:
            templates = await template_service.search_templates(search, db)
            
            # Apply additional filters
            if category:
                templates = [t for t in templates if t.category == category]
            if tag_list:
                templates = [
                    t for t in templates 
                    if any(tag in t.tags for tag in tag_list)
                ]
        else:
            templates = await template_service.get_templates(category, tag_list, db)
        
        return templates
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des templates: {str(e)}"
        )


@router.get("/{template_id}", response_model=TemplateInfo)
async def get_template(
    template_id: str,
    db: Session = Depends(get_db)
):
    """
    Récupérer un template spécifique par son ID
    
    - **template_id**: ID unique du template
    """
    try:
        template = await template_service.get_template(template_id, db)
        
        if not template:
            raise HTTPException(
                status_code=404,
                detail="Template non trouvé"
            )
        
        return template
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération du template: {str(e)}"
        )


@router.post("/upload", response_model=TemplateInfo)
async def upload_template(
    file: UploadFile = File(..., description="Fichier PowerPoint template"),
    name: str = Form(..., description="Nom du template"),
    description: str = Form(default="", description="Description du template"),
    category: str = Form(default="general", description="Catégorie du template"),
    tags: str = Form(default="", description="Tags séparés par virgules"),
    db: Session = Depends(get_db)
):
    """
    Uploader un nouveau template PowerPoint
    
    - **file**: Fichier PowerPoint (.pptx) à utiliser comme template
    - **name**: Nom descriptif du template
    - **description**: Description détaillée du template
    - **category**: Catégorie (business, education, creative, minimal, etc.)
    - **tags**: Tags pour faciliter la recherche, séparés par virgules
    """
    try:
        # Validate file type
        if not file.filename.lower().endswith('.pptx'):
            raise HTTPException(
                status_code=400,
                detail="Seuls les fichiers PowerPoint (.pptx) sont acceptés"
            )
        
        # Read file content
        content = await file.read()
        
        if len(content) == 0:
            raise HTTPException(
                status_code=400,
                detail="Fichier vide"
            )
        
        if len(content) > settings.max_file_size:
            raise HTTPException(
                status_code=413,
                detail=f"Fichier trop volumineux (max: {settings.max_file_size // 1024 // 1024}MB)"
            )
        
        # Parse tags
        tag_list = []
        if tags:
            tag_list = [tag.strip() for tag in tags.split(',') if tag.strip()]
        
        # Upload template
        template = await template_service.upload_template(
            file_content=content,
            filename=file.filename,
            name=name,
            description=description,
            category=category,
            tags=tag_list,
            db=db
        )
        
        return template
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de l'upload du template: {str(e)}"
        )


@router.get("/{template_id}/thumbnail")
async def get_template_thumbnail(
    template_id: str,
    db: Session = Depends(get_db)
):
    """
    Récupérer la vignette d'un template
    
    - **template_id**: ID unique du template
    """
    try:
        thumbnail_data = await template_service.get_template_thumbnail(template_id, db)
        
        if not thumbnail_data:
            raise HTTPException(
                status_code=404,
                detail="Vignette non trouvée"
            )
        
        return StreamingResponse(
            io.BytesIO(thumbnail_data),
            media_type="image/png",
            headers={"Cache-Control": "public, max-age=3600"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération de la vignette: {str(e)}"
        )


@router.put("/{template_id}", response_model=TemplateInfo)
async def update_template(
    template_id: str,
    name: Optional[str] = Form(None),
    description: Optional[str] = Form(None),
    category: Optional[str] = Form(None),
    tags: Optional[str] = Form(None),
    db: Session = Depends(get_db)
):
    """
    Mettre à jour les métadonnées d'un template
    
    - **template_id**: ID unique du template
    - **name**: Nouveau nom (optionnel)
    - **description**: Nouvelle description (optionnelle)
    - **category**: Nouvelle catégorie (optionnelle)
    - **tags**: Nouveaux tags, séparés par virgules (optionnel)
    """
    try:
        # Parse tags if provided
        tag_list = None
        if tags is not None:
            tag_list = [tag.strip() for tag in tags.split(',') if tag.strip()]
        
        # Update template
        template = await template_service.update_template(
            template_id=template_id,
            name=name,
            description=description,
            category=category,
            tags=tag_list,
            db=db
        )
        
        if not template:
            raise HTTPException(
                status_code=404,
                detail="Template non trouvé"
            )
        
        return template
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la mise à jour du template: {str(e)}"
        )


@router.delete("/{template_id}")
async def delete_template(
    template_id: str,
    db: Session = Depends(get_db)
):
    """
    Supprimer un template
    
    - **template_id**: ID unique du template à supprimer
    """
    try:
        success = await template_service.delete_template(template_id, db)
        
        if not success:
            raise HTTPException(
                status_code=404,
                detail="Template non trouvé"
            )
        
        return {"message": "Template supprimé avec succès"}
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la suppression du template: {str(e)}"
        )


@router.get("/categories/list")
async def get_categories(db: Session = Depends(get_db)):
    """
    Récupérer la liste des catégories de templates disponibles
    """
    try:
        categories = await template_service.get_categories(db)
        return {"categories": categories}
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des catégories: {str(e)}"
        )


@router.get("/tags/popular")
async def get_popular_tags(db: Session = Depends(get_db)):
    """
    Récupérer les tags les plus populaires
    """
    try:
        tags = await template_service.get_popular_tags(db)
        return {"tags": tags}
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des tags: {str(e)}"
        )


@router.post("/{template_id}/validate")
async def validate_template(
    template_id: str,
    db: Session = Depends(get_db)
):
    """
    Valider l'intégrité d'un template
    
    - **template_id**: ID unique du template à valider
    """
    try:
        is_valid = await template_service.validate_template_integrity(template_id, db)
        
        return {
            "template_id": template_id,
            "is_valid": is_valid,
            "message": "Template valide" if is_valid else "Template corrompu ou manquant"
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la validation du template: {str(e)}"
        )


@router.post("/cleanup")
async def cleanup_templates(
    days_old: int = Query(30, description="Nombre de jours pour considérer un template comme ancien"),
    db: Session = Depends(get_db)
):
    """
    Nettoyer les templates inutilisés et anciens
    
    - **days_old**: Nombre de jours pour considérer un template comme ancien (défaut: 30)
    """
    try:
        if days_old < 1:
            raise HTTPException(
                status_code=400,
                detail="Le nombre de jours doit être supérieur à 0"
            )
        
        cleaned_count = await template_service.cleanup_unused_templates(db, days_old)
        
        return {
            "message": "Nettoyage terminé",
            "cleaned_templates": cleaned_count
        }
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors du nettoyage: {str(e)}"
        )


@router.get("/stats/usage")
async def get_template_usage_stats(db: Session = Depends(get_db)):
    """
    Obtenir les statistiques d'utilisation des templates
    """
    try:
        # Get all templates
        templates = await template_service.get_templates(db=db)
        
        # Count usage from presentation history
        from ..models.database import PresentationHistory
        
        template_usage = {}
        for template in templates:
            usage_count = db.query(PresentationHistory).filter(
                PresentationHistory.template_id == template.id,
                PresentationHistory.is_deleted == False
            ).count()
            
            template_usage[template.id] = {
                "name": template.name,
                "category": template.category,
                "usage_count": usage_count,
                "created_at": template.created_at.isoformat() if template.created_at else None
            }
        
        # Sort by usage
        sorted_templates = sorted(
            template_usage.items(),
            key=lambda x: x[1]["usage_count"],
            reverse=True
        )
        
        return {
            "total_templates": len(templates),
            "template_usage": dict(sorted_templates[:10]),  # Top 10
            "categories": await template_service.get_categories(db)
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des statistiques: {str(e)}"
        )