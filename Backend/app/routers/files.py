from fastapi import APIRouter, Depends, HTTPException, File, UploadFile, Query
from fastapi.responses import FileResponse, StreamingResponse
from sqlalchemy.orm import Session
from typing import Optional, List
from datetime import datetime, timedelta
import os
import mimetypes

from ..models.database import get_db
from ..services.file_service import FileService
from ..config import settings


router = APIRouter(prefix="/api/files", tags=["File Management"])

file_service = FileService()


@router.post("/upload")
async def upload_file(
    file: UploadFile = File(..., description="Fichier à uploader"),
    upload_type: str = Query(default="powerpoint", description="Type d'upload: image, powerpoint, template"),
    db: Session = Depends(get_db)
):
    """
    Uploader un fichier
    
    - **file**: Fichier à uploader
    - **upload_type**: Type de fichier (image, powerpoint, template)
    """
    try:
        # Validate upload type
        valid_types = ["image", "powerpoint", "template"]
        if upload_type not in valid_types:
            raise HTTPException(
                status_code=400,
                detail=f"Type d'upload invalide. Types acceptés: {', '.join(valid_types)}"
            )
        
        # Upload file
        uploaded_file = await file_service.upload_file(file, upload_type, db)
        
        return {
            "file_id": uploaded_file.id,
            "original_filename": uploaded_file.original_filename,
            "stored_filename": uploaded_file.stored_filename,
            "file_size": uploaded_file.file_size,
            "mime_type": uploaded_file.mime_type,
            "upload_type": uploaded_file.upload_type,
            "created_at": uploaded_file.created_at.isoformat(),
            "expires_at": uploaded_file.expires_at.isoformat() if uploaded_file.expires_at else None,
            "download_url": f"/api/files/{uploaded_file.id}/download"
        }
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de l'upload: {str(e)}"
        )


@router.get("/{file_id}/info")
async def get_file_info(
    file_id: str,
    db: Session = Depends(get_db)
):
    """
    Obtenir les informations d'un fichier
    
    - **file_id**: ID unique du fichier
    """
    try:
        file_record = await file_service.get_file(file_id, db)
        
        if not file_record:
            raise HTTPException(
                status_code=404,
                detail="Fichier non trouvé"
            )
        
        # Check if expired
        is_expired = file_record.is_expired() if file_record.expires_at else False
        
        return {
            "file_id": file_record.id,
            "original_filename": file_record.original_filename,
            "stored_filename": file_record.stored_filename,
            "file_size": file_record.file_size,
            "mime_type": file_record.mime_type,
            "upload_type": file_record.upload_type,
            "file_hash": file_record.file_hash,
            "is_processed": file_record.is_processed,
            "created_at": file_record.created_at.isoformat(),
            "expires_at": file_record.expires_at.isoformat() if file_record.expires_at else None,
            "is_expired": is_expired,
            "download_url": f"/api/files/{file_record.id}/download" if not is_expired else None
        }
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des informations: {str(e)}"
        )


@router.get("/{file_id}/download")
async def download_file(
    file_id: str,
    db: Session = Depends(get_db)
):
    """
    Télécharger un fichier
    
    - **file_id**: ID unique du fichier à télécharger
    """
    try:
        file_record = await file_service.get_file(file_id, db)
        
        if not file_record:
            raise HTTPException(
                status_code=404,
                detail="Fichier non trouvé"
            )
        
        # Check if expired
        if file_record.is_expired():
            raise HTTPException(
                status_code=410,
                detail="Fichier expiré"
            )
        
        if not os.path.exists(file_record.file_path):
            raise HTTPException(
                status_code=404,
                detail="Fichier physique non trouvé"
            )
        
        return FileResponse(
            path=file_record.file_path,
            filename=file_record.original_filename,
            media_type=file_record.mime_type
        )
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors du téléchargement: {str(e)}"
        )


@router.get("/{file_id}/stream")
async def stream_file(
    file_id: str,
    db: Session = Depends(get_db)
):
    """
    Streamer un fichier (utile pour les images)
    
    - **file_id**: ID unique du fichier à streamer
    """
    try:
        file_content = await file_service.get_file_content(file_id, db)
        
        if not file_content:
            raise HTTPException(
                status_code=404,
                detail="Fichier non trouvé"
            )
        
        file_record = await file_service.get_file(file_id, db)
        
        # Check if expired
        if file_record and file_record.is_expired():
            raise HTTPException(
                status_code=410,
                detail="Fichier expiré"
            )
        
        media_type = file_record.mime_type if file_record else "application/octet-stream"
        
        return StreamingResponse(
            iter([file_content]),
            media_type=media_type,
            headers={"Cache-Control": "public, max-age=3600"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors du streaming: {str(e)}"
        )


@router.delete("/{file_id}")
async def delete_file(
    file_id: str,
    db: Session = Depends(get_db)
):
    """
    Supprimer un fichier
    
    - **file_id**: ID unique du fichier à supprimer
    """
    try:
        success = await file_service.delete_file(file_id, db)
        
        if not success:
            raise HTTPException(
                status_code=404,
                detail="Fichier non trouvé"
            )
        
        return {"message": "Fichier supprimé avec succès"}
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la suppression: {str(e)}"
        )


@router.get("/list")
async def list_files(
    upload_type: Optional[str] = Query(None, description="Filtrer par type d'upload"),
    limit: int = Query(default=50, description="Nombre maximum de fichiers à retourner"),
    offset: int = Query(default=0, description="Décalage pour la pagination"),
    db: Session = Depends(get_db)
):
    """
    Lister les fichiers uploadés
    
    - **upload_type**: Filtrer par type (image, powerpoint, template)
    - **limit**: Nombre maximum de fichiers (défaut: 50)
    - **offset**: Décalage pour la pagination (défaut: 0)
    """
    try:
        from ..models.database import FileUpload
        
        query = db.query(FileUpload)
        
        # Filter by upload type
        if upload_type:
            valid_types = ["image", "powerpoint", "template"]
            if upload_type not in valid_types:
                raise HTTPException(
                    status_code=400,
                    detail=f"Type invalide. Types acceptés: {', '.join(valid_types)}"
                )
            query = query.filter(FileUpload.upload_type == upload_type)
        
        # Filter out expired files
        query = query.filter(
            (FileUpload.expires_at.is_(None)) | 
            (FileUpload.expires_at > datetime.utcnow())
        )
        
        # Order by creation date (newest first)
        query = query.order_by(FileUpload.created_at.desc())
        
        # Apply pagination
        files = query.offset(offset).limit(limit).all()
        
        # Get total count
        total_count = query.count()
        
        return {
            "files": [
                {
                    "file_id": f.id,
                    "original_filename": f.original_filename,
                    "file_size": f.file_size,
                    "mime_type": f.mime_type,
                    "upload_type": f.upload_type,
                    "created_at": f.created_at.isoformat(),
                    "expires_at": f.expires_at.isoformat() if f.expires_at else None,
                    "download_url": f"/api/files/{f.id}/download"
                }
                for f in files
            ],
            "pagination": {
                "total": total_count,
                "limit": limit,
                "offset": offset,
                "has_more": offset + limit < total_count
            }
        }
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération de la liste: {str(e)}"
        )


@router.post("/cleanup")
async def cleanup_expired_files(db: Session = Depends(get_db)):
    """
    Nettoyer les fichiers expirés
    """
    try:
        deleted_files, deleted_presentations = await file_service.cleanup_expired_files(db)
        
        return {
            "message": "Nettoyage terminé",
            "deleted_files": deleted_files,
            "deleted_presentations": deleted_presentations
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors du nettoyage: {str(e)}"
        )


@router.get("/stats")
async def get_file_stats(db: Session = Depends(get_db)):
    """
    Obtenir les statistiques de stockage
    """
    try:
        stats = await file_service.get_storage_stats(db)
        
        return {
            "storage": {
                "total_files": stats["total_files"],
                "total_presentations": stats["total_presentations"],
                "total_size_mb": stats["total_size_bytes"] // 1024 // 1024,
                "upload_dir_size_mb": stats["upload_dir_size"] // 1024 // 1024,
                "generated_dir_size_mb": stats["generated_dir_size"] // 1024 // 1024,
                "expired_files": stats["expired_files"]
            },
            "limits": {
                "max_file_size_mb": settings.max_file_size // 1024 // 1024,
                "file_retention_hours": settings.file_retention_hours
            }
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des statistiques: {str(e)}"
        )


@router.post("/batch-upload")
async def batch_upload_files(
    files: List[UploadFile] = File(..., description="Liste de fichiers à uploader"),
    upload_type: str = Query(default="image", description="Type d'upload pour tous les fichiers"),
    db: Session = Depends(get_db)
):
    """
    Uploader plusieurs fichiers en une fois
    
    - **files**: Liste de fichiers à uploader
    - **upload_type**: Type d'upload pour tous les fichiers
    """
    try:
        if len(files) > 10:  # Limit batch size
            raise HTTPException(
                status_code=400,
                detail="Maximum 10 fichiers par batch"
            )
        
        results = []
        errors = []
        
        for file in files:
            try:
                uploaded_file = await file_service.upload_file(file, upload_type, db)
                results.append({
                    "file_id": uploaded_file.id,
                    "original_filename": uploaded_file.original_filename,
                    "file_size": uploaded_file.file_size,
                    "status": "success",
                    "download_url": f"/api/files/{uploaded_file.id}/download"
                })
            except Exception as e:
                errors.append({
                    "filename": file.filename,
                    "error": str(e),
                    "status": "error"
                })
        
        return {
            "message": f"{len(results)} fichiers uploadés avec succès, {len(errors)} erreurs",
            "successful_uploads": results,
            "errors": errors
        }
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de l'upload batch: {str(e)}"
        )


@router.get("/{file_id}/exists")
async def check_file_exists(
    file_id: str,
    db: Session = Depends(get_db)
):
    """
    Vérifier si un fichier existe et est accessible
    
    - **file_id**: ID unique du fichier
    """
    try:
        file_record = await file_service.get_file(file_id, db)
        
        if not file_record:
            return {"exists": False, "reason": "File record not found"}
        
        if file_record.is_expired():
            return {"exists": False, "reason": "File expired"}
        
        if not os.path.exists(file_record.file_path):
            return {"exists": False, "reason": "Physical file not found"}
        
        return {
            "exists": True,
            "file_id": file_record.id,
            "original_filename": file_record.original_filename,
            "file_size": file_record.file_size,
            "created_at": file_record.created_at.isoformat()
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la vérification: {str(e)}"
        )