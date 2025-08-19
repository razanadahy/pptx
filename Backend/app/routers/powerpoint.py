from fastapi import APIRouter, Depends, HTTPException, File, UploadFile, Form, BackgroundTasks
from fastapi.responses import FileResponse, StreamingResponse
from sqlalchemy.orm import Session
from typing import Optional, List
import os
import uuid
from datetime import datetime, timedelta
import io

from ..models.database import get_db, PresentationHistory
from ..models.powerpoint import (
    PowerPointRequest, PowerPointModifyRequest, PowerPointResponse,
    GenerationHistory, ErrorResponse
)
from ..services.powerpoint_service import PowerPointService
from ..services.file_service import FileService
from ..services.template_service import TemplateService
from ..config import settings
from ..utils.pptx_helpers import get_available_shapes, validate_shape_support


router = APIRouter(prefix="/api/powerpoint", tags=["PowerPoint Generation"])

powerpoint_service = PowerPointService()
file_service = FileService()
template_service = TemplateService()


@router.post("/create", response_model=PowerPointResponse)
async def create_powerpoint(
    request: PowerPointRequest,
    background_tasks: BackgroundTasks,
    db: Session = Depends(get_db)
):
    """
    Créer une nouvelle présentation PowerPoint avec les éléments spécifiés
    
    - **title**: Titre de la présentation
    - **slides**: Liste des slides avec leurs éléments
    - **template_id**: ID du template à utiliser (optionnel)
    - **theme_colors**: Couleurs du thème personnalisé (optionnel)
    - **master_font**: Police par défaut (optionnel)
    """
    try:
        # Validate request
        if len(request.slides) > settings.max_slides:
            raise HTTPException(
                status_code=400,
                detail=f"Nombre maximum de slides dépassé ({settings.max_slides})"
            )
        
        # Validate template if provided
        if request.template_id:
            template = await template_service.get_template(request.template_id, db)
            if not template:
                raise HTTPException(
                    status_code=404,
                    detail="Template non trouvé"
                )
        
        # Create presentation
        file_id, filename, filepath = await powerpoint_service.create_presentation(request)
        
        # Get file size
        file_size = os.path.getsize(filepath) if os.path.exists(filepath) else 0
        
        # Save to database
        with open(filepath, 'rb') as f:
            file_content = f.read()
        
        history_record = await file_service.save_generated_file(
            content=file_content,
            filename=filename,
            presentation_title=request.title,
            slide_count=len(request.slides),
            template_id=request.template_id,
            file_id=file_id,
            db=db
        )
        
        # Generate preview images in background
        background_tasks.add_task(
            _generate_preview_images,
            filepath,
            file_id,
            db
        )
        
        return PowerPointResponse(
            file_id=file_id,
            filename=filename,
            download_url=f"/api/powerpoint/download/{file_id}",
            preview_images=[],  # Will be populated by background task
            slide_count=len(request.slides),
            file_size=file_size,
            created_at=datetime.utcnow(),
            expires_at=datetime.utcnow() + timedelta(hours=settings.file_retention_hours)
        )
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la création de la présentation: {str(e)}"
        )


@router.post("/modify", response_model=PowerPointResponse)
async def modify_powerpoint(
    file: UploadFile = File(...),
    text_modifications: str = Form(default="[]"),
    add_elements: str = Form(default="{}"),
    slide_order: str = Form(default="[]"),
    remove_slides: str = Form(default="[]"),
    preserve_animations: bool = Form(default=True),
    preserve_formatting: bool = Form(default=True),
    background_tasks: BackgroundTasks = BackgroundTasks(),
    db: Session = Depends(get_db)
):
    """
    Modifier une présentation PowerPoint existante
    
    - **file**: Fichier PowerPoint à modifier
    - **text_modifications**: Modifications de texte (JSON string)
    - **add_elements**: Éléments à ajouter par slide (JSON string)
    - **slide_order**: Nouvel ordre des slides (JSON array)
    - **remove_slides**: Slides à supprimer (JSON array)
    - **preserve_animations**: Préserver les animations existantes
    - **preserve_formatting**: Préserver le formatage existant
    """
    try:
        import json
        
        # Upload original file
        uploaded_file = await file_service.upload_file(file, "powerpoint", db)
        
        # Parse JSON parameters
        try:
            text_modifications_list = json.loads(text_modifications)
            add_elements_dict = json.loads(add_elements)
            slide_order_list = json.loads(slide_order) if slide_order != "[]" else None
            remove_slides_list = json.loads(remove_slides) if remove_slides != "[]" else None
        except json.JSONDecodeError as e:
            raise HTTPException(
                status_code=400,
                detail=f"Erreur de parsing JSON: {str(e)}"
            )
        
        # Create modification request
        modify_request = PowerPointModifyRequest(
            text_modifications=text_modifications_list,
            add_elements=add_elements_dict if add_elements_dict else None,
            slide_order=slide_order_list,
            remove_slides=remove_slides_list,
            preserve_animations=preserve_animations,
            preserve_formatting=preserve_formatting
        )
        
        # Modify presentation
        file_id, filename, filepath = await powerpoint_service.modify_presentation(
            uploaded_file.file_path,
            modify_request
        )
        
        # Get file info
        file_size = os.path.getsize(filepath) if os.path.exists(filepath) else 0
        slide_count = await powerpoint_service.get_slide_count(filepath)
        
        # Save to database
        with open(filepath, 'rb') as f:
            file_content = f.read()
            
        history_record = await file_service.save_generated_file(
            content=file_content,
            filename=filename,
            presentation_title=f"Modified_{uploaded_file.original_filename}",
            slide_count=slide_count,
            file_id=file_id,
            db=db
        )
        
        # Generate preview images in background
        background_tasks.add_task(
            _generate_preview_images,
            filepath,
            file_id,
            db
        )
        
        # Clean up uploaded file
        background_tasks.add_task(
            file_service.delete_file,
            uploaded_file.id,
            db
        )
        
        return PowerPointResponse(
            file_id=file_id,
            filename=filename,
            download_url=f"/api/powerpoint/download/{file_id}",
            preview_images=[],
            slide_count=slide_count,
            file_size=file_size,
            created_at=datetime.utcnow(),
            expires_at=datetime.utcnow() + timedelta(hours=settings.file_retention_hours)
        )
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la modification de la présentation: {str(e)}"
        )


@router.get("/history", response_model=List[GenerationHistory])
async def get_history(
    limit: int = 50,
    db: Session = Depends(get_db)
):
    """
    Récupérer l'historique des générations de présentations
    
    - **limit**: Nombre maximum d'éléments à retourner (défaut: 50)
    """
    try:
        history = await file_service.get_presentation_history(limit, db)
        
        return [
            GenerationHistory(
                id=h.id,
                presentation_title=h.title,
                slide_count=h.slide_count,
                template_used=h.template_id,
                file_size=h.file_size,
                created_at=h.created_at,
                file_path=h.file_path,
                status=h.status
            )
            for h in history
        ]
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération de l'historique: {str(e)}"
        )


@router.get("/download/{file_id}")
async def download_powerpoint(
    file_id: str,
    db: Session = Depends(get_db)
):
    """
    Télécharger un fichier PowerPoint généré
    
    - **file_id**: ID unique du fichier à télécharger
    """
    try:
        presentation = await file_service.get_presentation(file_id, db)
        
        if not presentation:
            raise HTTPException(
                status_code=404,
                detail="Fichier non trouvé"
            )
        
        if not os.path.exists(presentation.file_path):
            raise HTTPException(
                status_code=404,
                detail="Fichier physique non trouvé"
            )
        
        # Check if file has expired
        if presentation.expires_at and datetime.utcnow() > presentation.expires_at:
            raise HTTPException(
                status_code=410,
                detail="Fichier expiré"
            )
        
        # Generate filename for download
        download_filename = f"{presentation.title.replace(' ', '_')}.pptx"
        
        return FileResponse(
            path=presentation.file_path,
            filename=download_filename,
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors du téléchargement: {str(e)}"
        )


@router.get("/preview/{file_id}")
async def get_preview_images(
    file_id: str,
    db: Session = Depends(get_db)
):
    """
    Récupérer les images d'aperçu d'une présentation
    
    - **file_id**: ID unique du fichier
    """
    try:
        presentation = await file_service.get_presentation(file_id, db)
        
        if not presentation:
            raise HTTPException(
                status_code=404,
                detail="Présentation non trouvée"
            )
        
        # Return preview URLs if available
        preview_urls = presentation.preview_urls if presentation.preview_urls else []
        
        return {
            "file_id": file_id,
            "preview_images": preview_urls,
            "slide_count": presentation.slide_count
        }
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des aperçus: {str(e)}"
        )


@router.delete("/{file_id}")
async def delete_presentation(
    file_id: str,
    db: Session = Depends(get_db)
):
    """
    Supprimer une présentation
    
    - **file_id**: ID unique du fichier à supprimer
    """
    try:
        presentation = await file_service.get_presentation(file_id, db)
        
        if not presentation:
            raise HTTPException(
                status_code=404,
                detail="Présentation non trouvée"
            )
        
        # Soft delete
        presentation.is_deleted = True
        db.commit()
        
        # Delete physical file
        try:
            if os.path.exists(presentation.file_path):
                os.remove(presentation.file_path)
        except:
            pass
        
        return {"message": "Présentation supprimée avec succès"}
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la suppression: {str(e)}"
        )


@router.post("/validate")
async def validate_request(request: PowerPointRequest):
    """
    Valider une requête de création PowerPoint sans créer le fichier
    
    - **request**: Données de la présentation à valider
    """
    try:
        # Validation basic
        if len(request.slides) > settings.max_slides:
            raise HTTPException(
                status_code=400,
                detail=f"Nombre maximum de slides dépassé ({settings.max_slides})"
            )
        
        # Validate each slide
        errors = []
        for i, slide in enumerate(request.slides):
            slide_errors = []
            
            # Check element count
            total_elements = len(slide.texts) + len(slide.images) + len(slide.shapes) + len(slide.lines)
            if total_elements > settings.max_elements_per_slide:
                slide_errors.append(f"Trop d'éléments ({total_elements}/{settings.max_elements_per_slide})")
            
            # Validate text elements
            for j, text_elem in enumerate(slide.texts):
                if not text_elem.content.strip():
                    slide_errors.append(f"Texte {j+1} vide")
            
            # Validate image elements
            for j, img_elem in enumerate(slide.images):
                if not img_elem.file_path and not img_elem.base64_data:
                    slide_errors.append(f"Image {j+1} sans données")
            
            if slide_errors:
                errors.append({
                    "slide_index": i,
                    "errors": slide_errors
                })
        
        if errors:
            return {
                "valid": False,
                "errors": errors
            }
        
        return {
            "valid": True,
            "message": "Requête valide",
            "estimated_file_size": len(request.slides) * 50000,  # Rough estimate
            "estimated_generation_time": len(request.slides) * 2  # Rough estimate in seconds
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la validation: {str(e)}"
        )


@router.get("/stats")
async def get_generation_stats(db: Session = Depends(get_db)):
    """
    Obtenir les statistiques de génération
    """
    try:
        # Get storage stats
        storage_stats = await file_service.get_storage_stats(db)
        
        # Get recent activity
        recent_presentations = db.query(PresentationHistory).filter(
            PresentationHistory.created_at >= datetime.utcnow() - timedelta(days=7),
            PresentationHistory.is_deleted == False
        ).count()
        
        return {
            "total_presentations": storage_stats["total_presentations"],
            "total_size_mb": storage_stats["total_size_bytes"] // 1024 // 1024,
            "recent_presentations_7d": recent_presentations,
            "storage_usage": {
                "upload_dir_mb": storage_stats["upload_dir_size"] // 1024 // 1024,
                "generated_dir_mb": storage_stats["generated_dir_size"] // 1024 // 1024
            },
            "expired_files": storage_stats["expired_files"]
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des statistiques: {str(e)}"
        )


@router.post("/extract-text")
async def extract_text_from_powerpoint(
    file: UploadFile = File(...),
    db: Session = Depends(get_db)
):
    """
    Extraire le texte d'un fichier PowerPoint existant
    
    - **file**: Fichier PowerPoint à analyser
    """
    try:
        # Upload file temporarily
        uploaded_file = await file_service.upload_file(file, "powerpoint", db)
        
        # Extract text
        texts = await powerpoint_service.extract_text(uploaded_file.file_path)
        slide_count = await powerpoint_service.get_slide_count(uploaded_file.file_path)
        
        # Clean up uploaded file
        await file_service.delete_file(uploaded_file.id, db)
        
        return {
            "filename": file.filename,
            "slide_count": slide_count,
            "texts": texts
        }
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de l'extraction du texte: {str(e)}"
        )


# Background task functions
async def _generate_preview_images(filepath: str, file_id: str, db: Session):
    """Background task to generate preview images"""
    try:
        preview_images = await powerpoint_service.generate_preview_images(filepath)
        
        if preview_images:
            # Update database with preview URLs
            presentation = db.query(PresentationHistory).filter(
                PresentationHistory.id == file_id
            ).first()
            
            if presentation:
                presentation.preview_urls = preview_images
                db.commit()
    except:
        pass  # Ignore errors in background tasks


@router.get("/debug/shapes")
async def get_shape_debug_info():
    """
    Obtenir des informations de debug sur les formes supportées
    """
    try:
        available_shapes = get_available_shapes()
        support_status = validate_shape_support()
        
        return {
            "available_shapes": list(available_shapes.keys()),
            "available_count": len(available_shapes),
            "support_status": support_status,
            "python_pptx_version": "0.6.23"  # From requirements.txt
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des informations de debug: {str(e)}"
        )


@router.get("/debug/file/{file_id}")
async def debug_file_info(file_id: str, db: Session = Depends(get_db)):
    """Debug information for a specific file"""
    try:
        presentation = await file_service.get_presentation(file_id, db)
        
        if not presentation:
            return {"error": "File not found in database", "file_id": file_id}
        
        file_exists = os.path.exists(presentation.file_path)
        file_size = os.path.getsize(presentation.file_path) if file_exists else 0
        
        return {
            "file_id": file_id,
            "database_record": {
                "title": presentation.title,
                "file_path": presentation.file_path,
                "file_size": presentation.file_size,
                "slide_count": presentation.slide_count,
                "status": presentation.status,
                "created_at": presentation.created_at.isoformat(),
                "expires_at": presentation.expires_at.isoformat() if presentation.expires_at else None,
                "is_deleted": presentation.is_deleted
            },
            "file_system": {
                "exists": file_exists,
                "actual_size": file_size,
                "directory": os.path.dirname(presentation.file_path),
                "filename": os.path.basename(presentation.file_path)
            }
        }
        
    except Exception as e:
        return {"error": str(e), "file_id": file_id}