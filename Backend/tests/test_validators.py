import pytest
from app.utils.validators import PowerPointValidators, SecurityValidators, BusinessValidators
from app.models.powerpoint import Position, Color, Font
from app.models.enums import AnimationType
from datetime import datetime, timedelta


class TestPowerPointValidators:
    
    def test_validate_slide_count_valid(self):
        """Test valid slide count"""
        slides = [{"title": f"Slide {i}"} for i in range(5)]
        result = PowerPointValidators.validate_slide_count(slides)
        assert result == slides
    
    def test_validate_slide_count_empty(self):
        """Test empty slides list"""
        with pytest.raises(ValueError, match="Au moins une slide est requise"):
            PowerPointValidators.validate_slide_count([])
    
    def test_validate_slide_count_too_many(self):
        """Test too many slides"""
        from app.config import settings
        slides = [{"title": f"Slide {i}"} for i in range(settings.max_slides + 1)]
        
        with pytest.raises(ValueError, match="Nombre maximum de slides dépassé"):
            PowerPointValidators.validate_slide_count(slides)
    
    def test_validate_elements_per_slide_valid(self):
        """Test valid number of elements per slide"""
        texts = [{"content": f"Text {i}"} for i in range(5)]
        images = [{"file_path": f"image{i}.png"} for i in range(3)]
        shapes = [{"type": "rectangle"}]
        lines = [{"start_x": 0, "start_y": 0, "end_x": 1, "end_y": 1}]
        
        result = PowerPointValidators.validate_elements_per_slide(texts, images, shapes, lines)
        assert result is True
    
    def test_validate_elements_per_slide_too_many(self):
        """Test too many elements per slide"""
        from app.config import settings
        texts = [{"content": f"Text {i}"} for i in range(settings.max_elements_per_slide)]
        images = [{"file_path": "image.png"}]  # This will exceed the limit
        
        with pytest.raises(ValueError, match="Trop d'éléments par slide"):
            PowerPointValidators.validate_elements_per_slide(texts, images, [], [])
    
    def test_validate_text_content_valid(self):
        """Test valid text content"""
        content = "This is valid text content."
        result = PowerPointValidators.validate_text_content(content)
        assert result == content.strip()
    
    def test_validate_text_content_empty(self):
        """Test empty text content"""
        with pytest.raises(ValueError, match="Le contenu du texte ne peut pas être vide"):
            PowerPointValidators.validate_text_content("")
        
        with pytest.raises(ValueError, match="Le contenu du texte ne peut pas être vide"):
            PowerPointValidators.validate_text_content("   ")
    
    def test_validate_text_content_too_long(self):
        """Test text content too long"""
        long_content = "x" * 10001
        with pytest.raises(ValueError, match="Le contenu du texte ne peut pas dépasser 10000 caractères"):
            PowerPointValidators.validate_text_content(long_content)
    
    def test_validate_text_content_control_chars(self):
        """Test text content with control characters"""
        content_with_ctrl = "Text with \x00 control char"
        with pytest.raises(ValueError, match="caractères de contrôle non autorisés"):
            PowerPointValidators.validate_text_content(content_with_ctrl)
        
        # But newlines and tabs should be allowed
        content_with_newline = "Text with\nnewline\tand tab"
        result = PowerPointValidators.validate_text_content(content_with_newline)
        assert result == content_with_newline
    
    def test_validate_position_valid(self):
        """Test valid position"""
        result = PowerPointValidators.validate_position(1.0, 2.0, 3.0, 1.5)
        assert result is True
    
    def test_validate_position_negative_coordinates(self):
        """Test negative coordinates"""
        with pytest.raises(ValueError, match="Les coordonnées ne peuvent pas être négatives"):
            PowerPointValidators.validate_position(-1.0, 2.0, 3.0, 1.5)
    
    def test_validate_position_zero_dimensions(self):
        """Test zero or negative dimensions"""
        with pytest.raises(ValueError, match="Les dimensions doivent être positives"):
            PowerPointValidators.validate_position(1.0, 2.0, 0.0, 1.5)
        
        with pytest.raises(ValueError, match="Les dimensions doivent être positives"):
            PowerPointValidators.validate_position(1.0, 2.0, 3.0, -1.5)
    
    def test_validate_position_exceeds_slide(self):
        """Test position exceeding slide boundaries"""
        with pytest.raises(ValueError, match="Les dimensions dépassent les limites de la slide"):
            PowerPointValidators.validate_position(1.0, 2.0, 25.0, 1.5)  # Width too large
        
        with pytest.raises(ValueError, match="L'élément dépasse les limites de la slide"):
            PowerPointValidators.validate_position(18.0, 2.0, 3.0, 1.5)  # x + width > 20
    
    def test_validate_color_valid(self):
        """Test valid color values"""
        result = PowerPointValidators.validate_color(128, 64, 255, 0.8)
        assert result is True
    
    def test_validate_color_invalid_rgb(self):
        """Test invalid RGB values"""
        with pytest.raises(ValueError, match="Les valeurs RGB doivent être entre 0 et 255"):
            PowerPointValidators.validate_color(-1, 64, 255)
        
        with pytest.raises(ValueError, match="Les valeurs RGB doivent être entre 0 et 255"):
            PowerPointValidators.validate_color(128, 256, 255)
    
    def test_validate_color_invalid_alpha(self):
        """Test invalid alpha values"""
        with pytest.raises(ValueError, match="La valeur alpha doit être entre 0.0 et 1.0"):
            PowerPointValidators.validate_color(128, 64, 255, -0.1)
        
        with pytest.raises(ValueError, match="La valeur alpha doit être entre 0.0 et 1.0"):
            PowerPointValidators.validate_color(128, 64, 255, 1.5)
    
    def test_validate_font_size_valid(self):
        """Test valid font size"""
        result = PowerPointValidators.validate_font_size(14)
        assert result == 14
    
    def test_validate_font_size_invalid(self):
        """Test invalid font size"""
        with pytest.raises(ValueError, match="La taille de police doit être entre 8 et 72"):
            PowerPointValidators.validate_font_size(7)
        
        with pytest.raises(ValueError, match="La taille de police doit être entre 8 et 72"):
            PowerPointValidators.validate_font_size(73)
    
    def test_validate_font_name_valid(self):
        """Test valid font name"""
        result = PowerPointValidators.validate_font_name("Arial")
        assert result == "Arial"
    
    def test_validate_font_name_empty(self):
        """Test empty font name"""
        with pytest.raises(ValueError, match="Le nom de la police ne peut pas être vide"):
            PowerPointValidators.validate_font_name("")
    
    def test_validate_font_name_dangerous_chars(self):
        """Test font name with dangerous characters"""
        with pytest.raises(ValueError, match="caractères non autorisés"):
            PowerPointValidators.validate_font_name("Arial<script>")
    
    def test_validate_animation_duration_valid(self):
        """Test valid animation duration"""
        result = PowerPointValidators.validate_animation_duration(2.5)
        assert result == 2.5
    
    def test_validate_animation_duration_invalid(self):
        """Test invalid animation duration"""
        with pytest.raises(ValueError, match="La durée d'animation doit être entre 0.1 et 10.0 secondes"):
            PowerPointValidators.validate_animation_duration(0.05)
        
        with pytest.raises(ValueError, match="La durée d'animation doit être entre 0.1 et 10.0 secondes"):
            PowerPointValidators.validate_animation_duration(15.0)
    
    def test_validate_animation_delay_valid(self):
        """Test valid animation delay"""
        result = PowerPointValidators.validate_animation_delay(3.0)
        assert result == 3.0
    
    def test_validate_animation_delay_invalid(self):
        """Test invalid animation delay"""
        with pytest.raises(ValueError, match="Le délai d'animation doit être entre 0.0 et 60.0 secondes"):
            PowerPointValidators.validate_animation_delay(-1.0)
        
        with pytest.raises(ValueError, match="Le délai d'animation doit être entre 0.0 et 60.0 secondes"):
            PowerPointValidators.validate_animation_delay(65.0)
    
    def test_validate_presentation_title_valid(self):
        """Test valid presentation title"""
        result = PowerPointValidators.validate_presentation_title("My Presentation")
        assert result == "My Presentation"
    
    def test_validate_presentation_title_empty(self):
        """Test empty presentation title"""
        with pytest.raises(ValueError, match="Le titre de la présentation ne peut pas être vide"):
            PowerPointValidators.validate_presentation_title("")
    
    def test_validate_presentation_title_too_long(self):
        """Test presentation title too long"""
        long_title = "x" * 256
        with pytest.raises(ValueError, match="Le titre ne peut pas dépasser 255 caractères"):
            PowerPointValidators.validate_presentation_title(long_title)
    
    def test_validate_tags_valid(self):
        """Test valid tags"""
        tags = ["business", "presentation", "template"]
        result = PowerPointValidators.validate_tags(tags)
        assert result == tags
    
    def test_validate_tags_empty(self):
        """Test empty tags list"""
        result = PowerPointValidators.validate_tags([])
        assert result == []
    
    def test_validate_tags_too_many(self):
        """Test too many tags"""
        tags = [f"tag{i}" for i in range(21)]
        with pytest.raises(ValueError, match="Maximum 20 tags autorisés"):
            PowerPointValidators.validate_tags(tags)
    
    def test_validate_tags_invalid_characters(self):
        """Test tags with invalid characters"""
        with pytest.raises(ValueError, match="Tag invalide"):
            PowerPointValidators.validate_tags(["valid-tag", "invalid@tag"])
    
    def test_validate_category_valid(self):
        """Test valid category"""
        result = PowerPointValidators.validate_category("business")
        assert result == "business"
    
    def test_validate_category_invalid(self):
        """Test invalid category"""
        with pytest.raises(ValueError, match="Catégorie invalide"):
            PowerPointValidators.validate_category("invalid-category")
    
    def test_validate_enum_value_valid(self):
        """Test valid enum value"""
        result = PowerPointValidators.validate_enum_value("fade_in", AnimationType, "animation")
        assert result == AnimationType.FADE_IN
    
    def test_validate_enum_value_invalid(self):
        """Test invalid enum value"""
        with pytest.raises(ValueError, match="animation invalide"):
            PowerPointValidators.validate_enum_value("invalid_animation", AnimationType, "animation")


class TestSecurityValidators:
    
    def test_validate_filename_valid(self):
        """Test valid filename"""
        result = SecurityValidators.validate_filename("document.pptx")
        assert result == "document.pptx"
    
    def test_validate_filename_path_traversal(self):
        """Test filename with path traversal"""
        with pytest.raises(ValueError, match="Nom de fichier dangereux détecté"):
            SecurityValidators.validate_filename("../../../etc/passwd")
        
        with pytest.raises(ValueError, match="Nom de fichier dangereux détecté"):
            SecurityValidators.validate_filename("folder\\file.txt")
    
    def test_validate_filename_dangerous_extension(self):
        """Test filename with dangerous extension"""
        with pytest.raises(ValueError, match="Type de fichier dangereux non autorisé"):
            SecurityValidators.validate_filename("malware.exe")
    
    def test_validate_mime_type_valid(self):
        """Test valid MIME type"""
        allowed_types = ["image/png", "image/jpeg"]
        result = SecurityValidators.validate_mime_type("image/png", allowed_types)
        assert result == "image/png"
    
    def test_validate_mime_type_invalid(self):
        """Test invalid MIME type"""
        allowed_types = ["image/png", "image/jpeg"]
        with pytest.raises(ValueError, match="Type de fichier non autorisé"):
            SecurityValidators.validate_mime_type("application/octet-stream", allowed_types)
    
    def test_sanitize_html_input(self):
        """Test HTML input sanitization"""
        html_input = '<script>alert("XSS")</script>Hello & "World"'
        result = SecurityValidators.sanitize_html_input(html_input)
        assert '<script>' not in result
        assert '&amp;' in result
        assert '&quot;' in result
    
    def test_validate_ip_address_valid(self):
        """Test valid IP addresses"""
        assert SecurityValidators.validate_ip_address("192.168.1.1") is True
        assert SecurityValidators.validate_ip_address("::1") is True
        assert SecurityValidators.validate_ip_address("127.0.0.1") is True
    
    def test_validate_ip_address_invalid(self):
        """Test invalid IP addresses"""
        assert SecurityValidators.validate_ip_address("256.256.256.256") is False
        assert SecurityValidators.validate_ip_address("not-an-ip") is False
    
    def test_validate_rate_limit_valid(self):
        """Test valid rate limit"""
        result = SecurityValidators.validate_rate_limit(45, 60, 50)
        assert result is True
    
    def test_validate_rate_limit_exceeded(self):
        """Test rate limit exceeded"""
        with pytest.raises(ValueError, match="Limite de taux dépassée"):
            SecurityValidators.validate_rate_limit(55, 60, 50)


class TestBusinessValidators:
    
    def test_validate_expiration_date_valid(self):
        """Test valid expiration date"""
        future_date = datetime.utcnow() + timedelta(days=7)
        result = BusinessValidators.validate_expiration_date(future_date)
        assert result == future_date
    
    def test_validate_expiration_date_past(self):
        """Test expiration date in the past"""
        past_date = datetime.utcnow() - timedelta(days=1)
        with pytest.raises(ValueError, match="La date d'expiration ne peut pas être dans le passé"):
            BusinessValidators.validate_expiration_date(past_date)
    
    def test_validate_expiration_date_too_far(self):
        """Test expiration date too far in the future"""
        far_future = datetime.utcnow() + timedelta(days=31)
        with pytest.raises(ValueError, match="La date d'expiration ne peut pas dépasser 30 jours"):
            BusinessValidators.validate_expiration_date(far_future)
    
    def test_validate_storage_quota_valid(self):
        """Test valid storage quota"""
        result = BusinessValidators.validate_storage_quota(1000000, 500000, 2000000)
        assert result is True
    
    def test_validate_storage_quota_exceeded(self):
        """Test storage quota exceeded"""
        with pytest.raises(ValueError, match="Quota de stockage dépassé"):
            BusinessValidators.validate_storage_quota(1500000, 600000, 2000000)
    
    def test_validate_concurrent_operations_valid(self):
        """Test valid concurrent operations"""
        result = BusinessValidators.validate_concurrent_operations(3, 5)
        assert result is True
    
    def test_validate_concurrent_operations_exceeded(self):
        """Test concurrent operations limit exceeded"""
        with pytest.raises(ValueError, match="Limite d'opérations simultanées atteinte"):
            BusinessValidators.validate_concurrent_operations(5, 5)