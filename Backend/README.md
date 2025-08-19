# PowerPoint Generator API

Une API FastAPI complète pour la génération automatique de présentations PowerPoint avec support des animations, templates, et éléments visuels avancés.

## 🚀 Fonctionnalités

### Génération de PowerPoint
- ✅ **Création depuis zéro** - Créez des présentations complètes programmatiquement
- ✅ **Modification de fichiers existants** - Modifiez le contenu de présentations existantes
- ✅ **Support complet des éléments** - Textes, images, formes, lignes avec formatage avancé
- ✅ **Animations complexes** - Plus de 10 types d'animations avec timing personnalisé
- ✅ **Templates personnalisés** - Utilisez vos propres templates PowerPoint

### Éléments supportés
- **📝 Texte** - Police, taille, couleurs, alignement, animations
- **🖼️ Images** - JPEG, PNG, GIF, BMP avec redimensionnement automatique
- **🔷 Formes** - Rectangles, cercles, flèches, étoiles, polygones
- **📏 Lignes** - Styles variés avec flèches de début/fin
- **🎬 Animations** - Fade, Slide, Fly, Zoom, Bounce, Rotate, etc.

### Gestion avancée
- **📂 Templates** - Upload, catégorisation, recherche
- **📁 Fichiers** - Gestion complète avec expiration automatique
- **📊 Statistiques** - Monitoring et analytics
- **🔒 Sécurité** - Validation stricte, limitation des types de fichiers

## 📋 Prérequis

- Python 3.8+
- pip ou poetry pour la gestion des dépendances

## 🛠️ Installation

1. **Cloner le repository**
```bash
git clone <repository-url>
cd PowerPoint/Backend
```

2. **Créer un environnement virtuel**
```bash
python -m venv venv
source venv/bin/activate  # Linux/Mac
# ou
venv\\Scripts\\activate  # Windows
```

3. **Installer les dépendances**
```bash
pip install -r requirements.txt
```

4. **Configurer les variables d'environnement** (optionnel)
```bash
cp .env.example .env
# Éditez .env avec vos paramètres
```

## 🚀 Démarrage

### Développement
```bash
uvicorn app.main:app --reload --host 0.0.0.0 --port 8000
```

### Production
```bash
uvicorn app.main:app --host 0.0.0.0 --port 8000
```

L'API sera accessible sur `http://localhost:8000`

- **Documentation interactive** : `http://localhost:8000/docs`
- **Documentation alternative** : `http://localhost:8000/redoc`

## 📖 Guide d'utilisation

### Création d'une présentation basique

```python
import requests

# Données de la présentation
presentation_data = {
    "title": "Ma Présentation",
    "author": "John Doe",
    "slides": [
        {
            "title": "Slide de titre",
            "texts": [
                {
                    "content": "Bienvenue dans ma présentation",
                    "position": {
                        "x": 1.0,
                        "y": 2.0, 
                        "width": 8.0,
                        "height": 1.5
                    },
                    "font": {
                        "name": "Arial",
                        "size": 24,
                        "bold": True,
                        "color": {"r": 0, "g": 0, "b": 0}
                    },
                    "alignment": "center"
                }
            ]
        }
    ]
}

# Créer la présentation
response = requests.post(
    "http://localhost:8000/api/powerpoint/create",
    json=presentation_data
)

result = response.json()
file_id = result["file_id"]
download_url = result["download_url"]
```

### Ajout d'éléments avancés

```python
# Slide avec image et formes
slide_with_elements = {
    "title": "Éléments visuels",
    "images": [
        {
            "file_path": "/path/to/image.png",
            # ou
            "base64_data": "data:image/png;base64,iVBORw0KGgoAAAA...",
            "position": {"x": 1, "y": 1, "width": 4, "height": 3},
            "animation": {
                "type": "fade_in",
                "duration": 2.0,
                "delay": 0.5
            }
        }
    ],
    "shapes": [
        {
            "shape_type": "rectangle",
            "position": {"x": 6, "y": 1, "width": 3, "height": 2},
            "fill_color": {"r": 255, "g": 0, "b": 0, "alpha": 0.8},
            "border_color": {"r": 0, "g": 0, "b": 0},
            "border_width": 2.0,
            "text_content": "Texte dans la forme",
            "animation": {
                "type": "slide_in",
                "direction": "left",
                "duration": 1.5
            }
        }
    ],
    "lines": [
        {
            "start_x": 2,
            "start_y": 5,
            "end_x": 8,
            "end_y": 5,
            "color": {"r": 0, "g": 0, "b": 255},
            "width": 3.0,
            "style": "solid",
            "arrow_end": True
        }
    ]
}
```

### Modification d'une présentation existante

```python
# Upload et modification
files = {"file": open("presentation.pptx", "rb")}
data = {
    "text_modifications": json.dumps([
        {
            "slide_index": 0,
            "search_text": "Ancien texte",
            "new_text": "Nouveau texte",
            "preserve_formatting": True
        }
    ]),
    "remove_slides": json.dumps([2, 3]),  # Supprimer slides 2 et 3
    "slide_order": json.dumps([0, 2, 1])  # Réorganiser
}

response = requests.post(
    "http://localhost:8000/api/powerpoint/modify",
    files=files,
    data=data
)
```

### Gestion des templates

```python
# Upload d'un template
files = {"file": open("template.pptx", "rb")}
data = {
    "name": "Template Corporate",
    "description": "Template pour présentations d'entreprise",
    "category": "business",
    "tags": "corporate,professional,business"
}

response = requests.post(
    "http://localhost:8000/api/templates/upload",
    files=files,
    data=data
)

template_id = response.json()["id"]

# Utiliser le template
presentation_data["template_id"] = template_id
```

## 🔧 Configuration

### Variables d'environnement

```bash
# .env
APP_NAME="PowerPoint Generator API"
DEBUG=true
MAX_FILE_SIZE=52428800  # 50MB
MAX_SLIDES=100
MAX_ELEMENTS_PER_SLIDE=50
FILE_RETENTION_HOURS=72
SECRET_KEY="your-secret-key-here"
DATABASE_URL="sqlite:///./powerpoint_generator.db"
```

### Paramètres principaux

| Paramètre | Défaut | Description |
|-----------|---------|-------------|
| `MAX_FILE_SIZE` | 50MB | Taille maximum des fichiers uploadés |
| `MAX_SLIDES` | 100 | Nombre maximum de slides par présentation |
| `MAX_ELEMENTS_PER_SLIDE` | 50 | Nombre maximum d'éléments par slide |
| `FILE_RETENTION_HOURS` | 72 | Durée de conservation des fichiers |

## 🧪 Tests

### Exécution des tests
```bash
# Tous les tests
pytest

# Tests avec couverture
pytest --cov=app --cov-report=html

# Tests spécifiques
pytest tests/test_powerpoint_service.py -v

# Tests d'intégration seulement
pytest -m integration
```

### Structure des tests
```
tests/
├── conftest.py              # Configuration des fixtures
├── test_api_endpoints.py    # Tests des endpoints API
├── test_powerpoint_service.py # Tests du service principal
├── test_validators.py       # Tests des validateurs
└── test_helpers.py         # Tests des utilitaires
```

## 📁 Structure du projet

```
Backend/
├── app/
│   ├── main.py                     # Point d'entrée FastAPI
│   ├── config.py                   # Configuration
│   ├── models/
│   │   ├── powerpoint.py           # Modèles Pydantic
│   │   ├── database.py             # Modèles SQLAlchemy
│   │   └── enums.py                # Énumérations
│   ├── services/
│   │   ├── powerpoint_service.py   # Service PowerPoint principal
│   │   ├── animation_service.py    # Gestion des animations
│   │   ├── template_service.py     # Gestion des templates
│   │   └── file_service.py         # Gestion des fichiers
│   ├── routers/
│   │   ├── powerpoint.py           # Routes PowerPoint
│   │   ├── templates.py            # Routes templates
│   │   └── files.py                # Routes fichiers
│   ├── utils/
│   │   ├── helpers.py              # Fonctions utilitaires
│   │   └── validators.py           # Validateurs
│   └── storage/
│       ├── uploads/                # Fichiers uploadés
│       ├── generated/              # PowerPoints générés
│       └── templates/              # Templates
├── tests/                          # Tests unitaires
├── requirements.txt                # Dépendances
└── README.md                       # Documentation
```

## 📚 API Reference

### Endpoints principaux

#### PowerPoint
- `POST /api/powerpoint/create` - Créer une nouvelle présentation
- `POST /api/powerpoint/modify` - Modifier une présentation existante  
- `GET /api/powerpoint/history` - Historique des générations
- `GET /api/powerpoint/download/{file_id}` - Télécharger un fichier
- `GET /api/powerpoint/stats` - Statistiques de génération

#### Templates
- `GET /api/templates/` - Liste des templates
- `POST /api/templates/upload` - Upload d'un template
- `GET /api/templates/{id}` - Détails d'un template
- `DELETE /api/templates/{id}` - Supprimer un template

#### Fichiers
- `POST /api/files/upload` - Upload de fichier
- `GET /api/files/{id}/info` - Informations sur un fichier
- `GET /api/files/list` - Liste des fichiers
- `GET /api/files/stats` - Statistiques de stockage

### Modèles de données

#### Position
```json
{
  "x": 1.0,
  "y": 2.0,
  "width": 4.0,
  "height": 1.5
}
```

#### Color
```json
{
  "r": 255,
  "g": 128,
  "b": 0,
  "alpha": 1.0
}
```

#### Font
```json
{
  "name": "Arial",
  "size": 14,
  "bold": false,
  "italic": false,
  "underline": false,
  "color": {"r": 0, "g": 0, "b": 0}
}
```

#### Animation
```json
{
  "type": "fade_in",
  "duration": 2.0,
  "delay": 0.5,
  "direction": "left",
  "trigger": "on_click"
}
```

## 🔒 Sécurité

### Mesures de sécurité implémentées
- ✅ Validation stricte des types de fichiers
- ✅ Limitation de taille des uploads
- ✅ Nettoyage automatique des fichiers temporaires
- ✅ Sanitisation des entrées utilisateur
- ✅ Protection contre les attaques par injection
- ✅ Rate limiting (configuration possible)
- ✅ Validation des tokens de téléchargement

### Types de fichiers autorisés
- **Images** : JPEG, PNG, GIF, BMP
- **PowerPoint** : .pptx uniquement
- **Tailles limites** : 50MB par défaut

## 🚀 Déploiement

### Docker (recommandé)
```dockerfile
FROM python:3.9-slim

WORKDIR /app
COPY requirements.txt .
RUN pip install -r requirements.txt

COPY app/ ./app/
EXPOSE 8000

CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8000"]
```

### Déploiement manuel
```bash
# Installation des dépendances de production
pip install -r requirements.txt

# Variables d'environnement de production
export DEBUG=false
export DATABASE_URL="postgresql://user:pass@host:5432/db"

# Démarrage avec Gunicorn
gunicorn app.main:app -w 4 -k uvicorn.workers.UvicornWorker --bind 0.0.0.0:8000
```

## 📊 Monitoring et logs

### Endpoints de monitoring
- `GET /health` - État de santé de l'API
- `GET /admin/stats` - Statistiques détaillées
- `POST /admin/cleanup` - Nettoyage manuel du système

### Logs structurés
L'API génère des logs structurés pour :
- Toutes les requêtes HTTP avec timing
- Erreurs détaillées avec stack traces
- Opérations de fichiers
- Statistiques d'utilisation

## 🤝 Contribution

1. Fork le projet
2. Créer une branche pour votre fonctionnalité (`git checkout -b feature/nouvelle-fonctionnalite`)
3. Commit vos changements (`git commit -am 'Ajout nouvelle fonctionnalité'`)
4. Push vers la branche (`git push origin feature/nouvelle-fonctionnalite`)
5. Ouvrir une Pull Request

## 🐛 Résolution de problèmes

### Problèmes courants

#### Erreur "Fichier trop volumineux"
```python
# Augmenter la limite dans config.py
MAX_FILE_SIZE = 100 * 1024 * 1024  # 100MB
```

#### Problème d'import python-pptx
```bash
pip install --upgrade python-pptx
```

#### Base de données verrouillée
```bash
# Supprimer le fichier de base de données
rm powerpoint_generator.db
# Redémarrer l'API pour recréer les tables
```

#### Erreurs de mémoire avec de gros fichiers
```python
# Réduire les limites dans config.py
MAX_ELEMENTS_PER_SLIDE = 20
MAX_SLIDES = 50
```

### Logs de debug
```python
# Activer les logs détaillés
import logging
logging.basicConfig(level=logging.DEBUG)
```

## 📄 Licence

Ce projet est sous licence MIT. Voir le fichier `LICENSE` pour plus de détails.

## 📞 Support

- **Issues GitHub** : [Créer un issue](https://github.com/your-repo/issues)
- **Documentation API** : `http://localhost:8000/docs`
- **Email** : support@yourcompany.com

## 🗺️ Roadmap

### Version 2.0 (Prévue)
- [ ] Support des fichiers PowerPoint .ppt (Office 97-2003)
- [ ] Génération de miniatures d'aperçu réelles
- [ ] API de collaboration temps réel
- [ ] Templates avec variables dynamiques
- [ ] Export vers d'autres formats (PDF, images)
- [ ] Intégration avec services cloud (Google Drive, OneDrive)
- [ ] Interface web d'administration
- [ ] Support multilingue des templates

### Améliorations techniques
- [ ] Cache Redis pour les performances
- [ ] Queue de tâches avec Celery
- [ ] Base de données PostgreSQL en production
- [ ] Monitoring avec Prometheus
- [ ] API GraphQL alternative
- [ ] Webhooks pour notifications
- [ ] Authentification JWT avancée
- [ ] Rate limiting par utilisateur

---

**Développé avec ❤️ en Python & FastAPI**