from fastapi import FastAPI, Request, HTTPException, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.middleware.trustedhost import TrustedHostMiddleware
from fastapi.responses import JSONResponse
from fastapi.openapi.docs import get_swagger_ui_html, get_redoc_html
from fastapi.openapi.utils import get_openapi
from sqlalchemy.orm import Session
import time
import logging
from contextlib import asynccontextmanager

from .config import settings
from .models.database import create_tables, get_db, DatabaseManager
from .routers import powerpoint, templates, files
from .utils.helpers import log_operation


# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s"
)
logger = logging.getLogger(__name__)


@asynccontextmanager
async def lifespan(app: FastAPI):
    """Application lifespan events"""
    # Startup
    logger.info("Starting PowerPoint Generator API...")
    
    # Create database tables
    try:
        create_tables()
        logger.info("Database tables created successfully")
    except Exception as e:
        logger.error(f"Failed to create database tables: {e}")
        raise
    
    # Ensure storage directories exist
    try:
        from .services.file_service import FileService
        file_service = FileService()
        await file_service.ensure_directories()
        logger.info("Storage directories ensured")
    except Exception as e:
        logger.error(f"Failed to create storage directories: {e}")
        raise
    
    logger.info("API startup completed")
    
    yield
    
    # Shutdown
    logger.info("Shutting down PowerPoint Generator API...")


# Initialize FastAPI app
app = FastAPI(
    title=settings.app_name,
    description="""
    API complète pour la génération automatique de présentations PowerPoint.
    
    ## Fonctionnalités principales
    
    * **Création de PowerPoint depuis zéro** - Créez des présentations avec textes, images, formes et animations
    * **Modification de PowerPoint existant** - Modifiez le contenu de présentations existantes
    * **Gestion de templates** - Uploadez et utilisez des templates personnalisés
    * **Gestion de fichiers** - Upload, téléchargement et gestion des fichiers
    * **Historique des générations** - Suivez toutes vos créations
    
    ## Types d'éléments supportés
    
    * **Texte** - Avec formatage complet (police, couleurs, alignement, animations)
    * **Images** - Support des formats JPEG, PNG, GIF, BMP
    * **Formes** - Rectangles, cercles, flèches, étoiles, etc.
    * **Lignes** - Avec différents styles et flèches
    * **Animations** - Multiples types d'animations avec timing personnalisé
    
    ## Sécurité et performance
    
    * Validation stricte des données d'entrée
    * Gestion des erreurs robuste
    * Nettoyage automatique des fichiers temporaires
    * Limitation de taille des fichiers
    * API rate limiting
    """,
    version=settings.app_version,
    docs_url="/docs" if settings.debug else None,
    redoc_url="/redoc" if settings.debug else None,
    openapi_url="/openapi.json" if settings.debug else None,
    lifespan=lifespan
)

# Add CORS middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"] if settings.debug else ["http://localhost:3000"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Add trusted host middleware for production
if not settings.debug:
    app.add_middleware(
        TrustedHostMiddleware,
        allowed_hosts=["localhost", "127.0.0.1", "*.example.com"]
    )


@app.middleware("http")
async def logging_middleware(request: Request, call_next):
    """Log all requests with timing"""
    start_time = time.time()
    
    # Get client info
    client_ip = request.client.host
    user_agent = request.headers.get("user-agent", "")
    
    try:
        response = await call_next(request)
        process_time = time.time() - start_time
        
        # Log successful requests
        log_operation(
            f"{request.method} {request.url.path}",
            {
                "status_code": response.status_code,
                "process_time": process_time,
                "client_ip": client_ip,
                "user_agent": user_agent
            }
        )
        
        # Add timing header
        response.headers["X-Process-Time"] = str(process_time)
        
        return response
        
    except Exception as e:
        process_time = time.time() - start_time
        
        # Log errors
        log_operation(
            f"ERROR {request.method} {request.url.path}",
            {
                "error": str(e),
                "process_time": process_time,
                "client_ip": client_ip,
                "user_agent": user_agent
            },
            level="error"
        )
        
        raise


@app.exception_handler(HTTPException)
async def http_exception_handler(request: Request, exc: HTTPException):
    """Custom HTTP exception handler"""
    return JSONResponse(
        status_code=exc.status_code,
        content={
            "error": exc.detail,
            "status_code": exc.status_code,
            "timestamp": time.time()
        }
    )


@app.exception_handler(Exception)
async def general_exception_handler(request: Request, exc: Exception):
    """General exception handler"""
    logger.error(f"Unhandled exception: {exc}", exc_info=True)
    
    return JSONResponse(
        status_code=500,
        content={
            "error": "Erreur interne du serveur",
            "details": str(exc) if settings.debug else "Une erreur inattendue s'est produite",
            "status_code": 500,
            "timestamp": time.time()
        }
    )


# Include routers
app.include_router(powerpoint.router)
app.include_router(templates.router)
app.include_router(files.router)


# Root endpoint
@app.get("/", tags=["Root"])
async def root():
    """Point d'entrée de l'API"""
    return {
        "message": "Bienvenue sur l'API PowerPoint Generator",
        "version": settings.app_version,
        "docs_url": "/docs" if settings.debug else None,
        "status": "running",
        "timestamp": time.time()
    }


# Health check endpoint
@app.get("/health", tags=["Health"])
async def health_check(db: Session = Depends(get_db)):
    """Vérification de l'état de santé de l'API"""
    try:
        # Check database connection
        db.execute("SELECT 1")
        
        # Check storage directories
        import os
        storage_ok = all([
            os.path.exists(settings.upload_dir),
            os.path.exists(settings.generated_dir),
            os.path.exists(settings.templates_dir)
        ])
        
        return {
            "status": "healthy",
            "database": "connected",
            "storage": "ok" if storage_ok else "warning",
            "timestamp": time.time(),
            "version": settings.app_version
        }
        
    except Exception as e:
        return JSONResponse(
            status_code=503,
            content={
                "status": "unhealthy",
                "database": "error",
                "error": str(e),
                "timestamp": time.time()
            }
        )


# System info endpoint (debug only)
@app.get("/system/info", tags=["System"])
async def system_info():
    """Informations système (mode debug uniquement)"""
    if not settings.debug:
        raise HTTPException(status_code=404, detail="Not found")
    
    import psutil
    import sys
    
    return {
        "python_version": sys.version,
        "platform": sys.platform,
        "cpu_count": psutil.cpu_count(),
        "memory": {
            "total": psutil.virtual_memory().total,
            "available": psutil.virtual_memory().available,
            "percent": psutil.virtual_memory().percent
        },
        "disk": {
            "total": psutil.disk_usage('/').total,
            "free": psutil.disk_usage('/').free,
            "percent": psutil.disk_usage('/').percent
        },
        "settings": {
            "max_file_size_mb": settings.max_file_size // 1024 // 1024,
            "max_slides": settings.max_slides,
            "file_retention_hours": settings.file_retention_hours
        }
    }


# Database management endpoints
@app.post("/admin/cleanup", tags=["Admin"])
async def cleanup_system(db: Session = Depends(get_db)):
    """Nettoyage général du système"""
    try:
        # Cleanup expired files
        from .services.file_service import FileService
        file_service = FileService()
        deleted_files, deleted_presentations = await file_service.cleanup_expired_files(db)
        
        # Cleanup unused templates
        from .services.template_service import TemplateService
        template_service = TemplateService()
        cleaned_templates = await template_service.cleanup_unused_templates(db, 30)
        
        return {
            "message": "Nettoyage système terminé",
            "deleted_files": deleted_files,
            "deleted_presentations": deleted_presentations,
            "cleaned_templates": cleaned_templates,
            "timestamp": time.time()
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors du nettoyage: {str(e)}"
        )


@app.get("/admin/stats", tags=["Admin"])
async def get_system_stats(db: Session = Depends(get_db)):
    """Statistiques générales du système"""
    try:
        # Get database stats
        stats = DatabaseManager.get_usage_stats(24)  # Last 24 hours
        
        # Get storage stats
        from .services.file_service import FileService
        file_service = FileService()
        storage_stats = await file_service.get_storage_stats(db)
        
        return {
            "api_stats": stats,
            "storage_stats": storage_stats,
            "timestamp": time.time()
        }
        
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Erreur lors de la récupération des statistiques: {str(e)}"
        )


# Custom OpenAPI schema
def custom_openapi():
    if app.openapi_schema:
        return app.openapi_schema
    
    openapi_schema = get_openapi(
        title=settings.app_name,
        version=settings.app_version,
        description="""
        API complète pour la génération automatique de présentations PowerPoint.
        
        Cette API permet de créer, modifier et gérer des présentations PowerPoint
        de manière programmatique avec support complet des animations, templates,
        et éléments visuels.
        """,
        routes=app.routes,
    )
    
    # Add custom tags
    openapi_schema["tags"] = [
        {
            "name": "PowerPoint Generation",
            "description": "Création et modification de présentations PowerPoint"
        },
        {
            "name": "Templates",
            "description": "Gestion des templates PowerPoint"
        },
        {
            "name": "File Management",
            "description": "Upload et gestion des fichiers"
        },
        {
            "name": "System",
            "description": "Informations système et monitoring"
        },
        {
            "name": "Admin",
            "description": "Fonctions d'administration"
        }
    ]
    
    app.openapi_schema = openapi_schema
    return app.openapi_schema


app.openapi = custom_openapi


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(
        "app.main:app",
        host="0.0.0.0",
        port=8000,
        reload=settings.debug,
        log_level="info"
    )