import pytest
import json
import tempfile
import os
from fastapi.testclient import TestClient
from unittest.mock import patch

from app.models.powerpoint import PowerPointRequest, SlideData, TextElement, Position, Color, Font


class TestPowerPointEndpoints:
    
    def test_root_endpoint(self, test_client):
        """Test root endpoint"""
        response = test_client.get("/")
        
        assert response.status_code == 200
        data = response.json()
        assert "message" in data
        assert "version" in data
        assert data["status"] == "running"
    
    def test_health_check(self, test_client):
        """Test health check endpoint"""
        response = test_client.get("/health")
        
        assert response.status_code == 200
        data = response.json()
        assert data["status"] == "healthy"
        assert "database" in data
        assert "timestamp" in data
    
    def test_create_powerpoint_basic(self, test_client, sample_powerpoint_request):
        """Test basic PowerPoint creation"""
        response = test_client.post(
            "/api/powerpoint/create",
            json=sample_powerpoint_request.dict()
        )
        
        assert response.status_code == 200
        data = response.json()
        
        assert "file_id" in data
        assert "filename" in data
        assert "download_url" in data
        assert "slide_count" in data
        assert data["slide_count"] == len(sample_powerpoint_request.slides)
    
    def test_create_powerpoint_invalid_data(self, test_client):
        """Test PowerPoint creation with invalid data"""
        invalid_request = {
            "title": "",  # Empty title should fail
            "slides": []  # Empty slides should fail
        }
        
        response = test_client.post("/api/powerpoint/create", json=invalid_request)
        assert response.status_code in [400, 422]  # Validation error
    
    def test_create_powerpoint_too_many_slides(self, test_client):
        """Test PowerPoint creation with too many slides"""
        from app.config import settings
        
        # Create request with more slides than allowed
        slides = []
        for i in range(settings.max_slides + 1):
            slides.append({
                "title": f"Slide {i}",
                "texts": []
            })
        
        request_data = {
            "title": "Too Many Slides",
            "slides": slides
        }
        
        response = test_client.post("/api/powerpoint/create", json=request_data)
        assert response.status_code == 400
    
    def test_modify_powerpoint(self, test_client, sample_powerpoint_data):
        """Test PowerPoint modification"""
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pptx') as tmp_file:
            tmp_file.write(sample_powerpoint_data)
            tmp_file.flush()
            
            # Test modification
            files = {"file": ("test.pptx", open(tmp_file.name, 'rb'), "application/vnd.openxmlformats-officedocument.presentationml.presentation")}
            data = {
                "text_modifications": json.dumps([{
                    "slide_index": 0,
                    "search_text": "Test",
                    "new_text": "Modified",
                    "preserve_formatting": True
                }])
            }
            
            response = test_client.post("/api/powerpoint/modify", files=files, data=data)
            
            # Close the file before cleanup
            files["file"][1].close()
            
            assert response.status_code == 200
            response_data = response.json()
            assert "file_id" in response_data
            
            # Clean up
            os.remove(tmp_file.name)
    
    def test_get_history(self, test_client):
        """Test getting presentation history"""
        response = test_client.get("/api/powerpoint/history")
        
        assert response.status_code == 200
        data = response.json()
        assert isinstance(data, list)
    
    def test_validate_request(self, test_client, sample_powerpoint_request):
        """Test request validation"""
        response = test_client.post(
            "/api/powerpoint/validate",
            json=sample_powerpoint_request.dict()
        )
        
        assert response.status_code == 200
        data = response.json()
        assert "valid" in data
        assert data["valid"] is True
    
    def test_get_stats(self, test_client):
        """Test getting generation stats"""
        response = test_client.get("/api/powerpoint/stats")
        
        assert response.status_code == 200
        data = response.json()
        assert "total_presentations" in data
        assert "storage_usage" in data
    
    def test_extract_text_from_powerpoint(self, test_client, sample_powerpoint_data):
        """Test text extraction from PowerPoint"""
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pptx') as tmp_file:
            tmp_file.write(sample_powerpoint_data)
            tmp_file.flush()
            
            files = {"file": ("test.pptx", open(tmp_file.name, 'rb'), "application/vnd.openxmlformats-officedocument.presentationml.presentation")}
            
            response = test_client.post("/api/powerpoint/extract-text", files=files)
            
            # Close file before cleanup
            files["file"][1].close()
            
            assert response.status_code == 200
            data = response.json()
            assert "filename" in data
            assert "slide_count" in data
            assert "texts" in data
            
            # Clean up
            os.remove(tmp_file.name)
    
    def test_download_nonexistent_file(self, test_client):
        """Test downloading non-existent file"""
        response = test_client.get("/api/powerpoint/download/nonexistent-id")
        assert response.status_code == 404
    
    def test_delete_nonexistent_presentation(self, test_client):
        """Test deleting non-existent presentation"""
        response = test_client.delete("/api/powerpoint/nonexistent-id")
        assert response.status_code == 404


class TestTemplateEndpoints:
    
    def test_get_templates(self, test_client):
        """Test getting templates list"""
        response = test_client.get("/api/templates/")
        
        assert response.status_code == 200
        data = response.json()
        assert isinstance(data, list)
    
    def test_get_templates_with_filters(self, test_client):
        """Test getting templates with filters"""
        response = test_client.get("/api/templates/?category=business&tags=professional")
        
        assert response.status_code == 200
        data = response.json()
        assert isinstance(data, list)
    
    def test_search_templates(self, test_client):
        """Test searching templates"""
        response = test_client.get("/api/templates/?search=business")
        
        assert response.status_code == 200
        data = response.json()
        assert isinstance(data, list)
    
    def test_upload_template(self, test_client, sample_powerpoint_data):
        """Test template upload"""
        files = {"file": ("template.pptx", sample_powerpoint_data, "application/vnd.openxmlformats-officedocument.presentationml.presentation")}
        data = {
            "name": "Test Template",
            "description": "A test template",
            "category": "business",
            "tags": "test,sample"
        }
        
        response = test_client.post("/api/templates/upload", files=files, data=data)
        
        assert response.status_code == 200
        response_data = response.json()
        assert "id" in response_data
        assert response_data["name"] == "Test Template"
    
    def test_upload_invalid_template(self, test_client):
        """Test uploading invalid template"""
        files = {"file": ("test.txt", b"not a powerpoint file", "text/plain")}
        data = {"name": "Invalid Template"}
        
        response = test_client.post("/api/templates/upload", files=files, data=data)
        assert response.status_code == 400
    
    def test_get_nonexistent_template(self, test_client):
        """Test getting non-existent template"""
        response = test_client.get("/api/templates/nonexistent-id")
        assert response.status_code == 404
    
    def test_get_categories(self, test_client):
        """Test getting template categories"""
        response = test_client.get("/api/templates/categories/list")
        
        assert response.status_code == 200
        data = response.json()
        assert "categories" in data
        assert isinstance(data["categories"], list)
    
    def test_get_popular_tags(self, test_client):
        """Test getting popular tags"""
        response = test_client.get("/api/templates/tags/popular")
        
        assert response.status_code == 200
        data = response.json()
        assert "tags" in data
        assert isinstance(data["tags"], list)


class TestFileEndpoints:
    
    def test_upload_image_file(self, test_client, sample_image_data):
        """Test uploading image file"""
        files = {"file": ("test.png", sample_image_data, "image/png")}
        
        response = test_client.post("/api/files/upload?upload_type=image", files=files)
        
        assert response.status_code == 200
        data = response.json()
        assert "file_id" in data
        assert "download_url" in data
    
    def test_upload_invalid_file_type(self, test_client):
        """Test uploading invalid file type"""
        files = {"file": ("test.exe", b"fake executable", "application/octet-stream")}
        
        response = test_client.post("/api/files/upload", files=files)
        assert response.status_code == 400
    
    def test_get_file_info(self, test_client, sample_image_data):
        """Test getting file info"""
        # First upload a file
        files = {"file": ("test.png", sample_image_data, "image/png")}
        upload_response = test_client.post("/api/files/upload?upload_type=image", files=files)
        file_id = upload_response.json()["file_id"]
        
        # Then get its info
        response = test_client.get(f"/api/files/{file_id}/info")
        
        assert response.status_code == 200
        data = response.json()
        assert data["file_id"] == file_id
        assert "file_size" in data
        assert "mime_type" in data
    
    def test_list_files(self, test_client):
        """Test listing files"""
        response = test_client.get("/api/files/list")
        
        assert response.status_code == 200
        data = response.json()
        assert "files" in data
        assert "pagination" in data
        assert isinstance(data["files"], list)
    
    def test_list_files_with_filters(self, test_client):
        """Test listing files with filters"""
        response = test_client.get("/api/files/list?upload_type=image&limit=10")
        
        assert response.status_code == 200
        data = response.json()
        assert "files" in data
    
    def test_get_file_stats(self, test_client):
        """Test getting file statistics"""
        response = test_client.get("/api/files/stats")
        
        assert response.status_code == 200
        data = response.json()
        assert "storage" in data
        assert "limits" in data
    
    def test_batch_upload(self, test_client, sample_image_data):
        """Test batch file upload"""
        files = [
            ("files", ("test1.png", sample_image_data, "image/png")),
            ("files", ("test2.png", sample_image_data, "image/png"))
        ]
        
        response = test_client.post("/api/files/batch-upload?upload_type=image", files=files)
        
        assert response.status_code == 200
        data = response.json()
        assert "successful_uploads" in data
        assert len(data["successful_uploads"]) == 2
    
    def test_check_file_exists(self, test_client, sample_image_data):
        """Test checking if file exists"""
        # First upload a file
        files = {"file": ("test.png", sample_image_data, "image/png")}
        upload_response = test_client.post("/api/files/upload?upload_type=image", files=files)
        file_id = upload_response.json()["file_id"]
        
        # Check if it exists
        response = test_client.get(f"/api/files/{file_id}/exists")
        
        assert response.status_code == 200
        data = response.json()
        assert data["exists"] is True
    
    def test_check_nonexistent_file(self, test_client):
        """Test checking non-existent file"""
        response = test_client.get("/api/files/nonexistent-id/exists")
        
        assert response.status_code == 200
        data = response.json()
        assert data["exists"] is False


class TestErrorHandling:
    
    def test_404_endpoint(self, test_client):
        """Test non-existent endpoint"""
        response = test_client.get("/nonexistent")
        assert response.status_code == 404
    
    def test_invalid_json(self, test_client):
        """Test invalid JSON in request"""
        response = test_client.post(
            "/api/powerpoint/create",
            data="invalid json",
            headers={"Content-Type": "application/json"}
        )
        assert response.status_code == 422
    
    def test_missing_required_fields(self, test_client):
        """Test missing required fields"""
        incomplete_request = {
            "slides": [{"title": "Test"}]
            # Missing "title" field
        }
        
        response = test_client.post("/api/powerpoint/create", json=incomplete_request)
        assert response.status_code == 422
    
    def test_invalid_file_upload(self, test_client):
        """Test invalid file upload"""
        # Try to upload without file
        response = test_client.post("/api/files/upload")
        assert response.status_code == 422
    
    def test_file_too_large(self, test_client):
        """Test uploading file that's too large"""
        # Create a large fake file
        large_data = b"x" * (100 * 1024 * 1024)  # 100MB
        files = {"file": ("large.png", large_data, "image/png")}
        
        response = test_client.post("/api/files/upload", files=files)
        assert response.status_code == 400


class TestAdminEndpoints:
    
    def test_cleanup_system(self, test_client):
        """Test system cleanup"""
        response = test_client.post("/admin/cleanup")
        
        assert response.status_code == 200
        data = response.json()
        assert "message" in data
        assert "deleted_files" in data
        assert "deleted_presentations" in data
    
    def test_get_system_stats(self, test_client):
        """Test getting system statistics"""
        response = test_client.get("/admin/stats")
        
        assert response.status_code == 200
        data = response.json()
        assert "api_stats" in data
        assert "storage_stats" in data