"""
Unit tests for Excel to JSON converter
"""

import unittest
import sys
from pathlib import Path
from datetime import datetime

# Add parent directory to path
sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_to_json_converter import ExcelToJsonConverter
import config


class TestTagNormalization(unittest.TestCase):
    """Test tag normalization functionality"""
    
    def setUp(self):
        self.converter = ExcelToJsonConverter('dummy.xlsx', config)
    
    def test_normalize_tag_basic(self):
        """Test basic tag normalization"""
        self.assertEqual(self.converter.normalize_tag("App Dev"), "app-dev")
        self.assertEqual(self.converter.normalize_tag("  Python  "), "python")
        self.assertEqual(self.converter.normalize_tag("How-To"), "how-to")
    
    def test_normalize_tag_special_chars(self):
        """Test tag normalization with special characters"""
        self.assertEqual(self.converter.normalize_tag("C++ Programming"), "c-programming")
        self.assertEqual(self.converter.normalize_tag("AI & ML"), "ai-ml")
        self.assertEqual(self.converter.normalize_tag("Node.js"), "nodejs")
    
    def test_normalize_tag_spaces(self):
        """Test tag normalization with multiple spaces"""
        self.assertEqual(self.converter.normalize_tag("Building  GenAI  Apps"), "building-genai-apps")
        self.assertEqual(self.converter.normalize_tag("How To Guide"), "how-to-guide")
    
    def test_normalize_tag_empty(self):
        """Test tag normalization with empty/invalid input"""
        self.assertIsNone(self.converter.normalize_tag(""))
        self.assertIsNone(self.converter.normalize_tag("   "))
        self.assertIsNone(self.converter.normalize_tag("---"))
    
    def test_normalize_tag_case_conversion(self):
        """Test case conversion"""
        self.assertEqual(self.converter.normalize_tag("PYTHON"), "python")
        self.assertEqual(self.converter.normalize_tag("PyThOn"), "python")


class TestTagMerging(unittest.TestCase):
    """Test tag merging functionality"""
    
    def setUp(self):
        self.converter = ExcelToJsonConverter('dummy.xlsx', config)
    
    def test_merge_preserves_order(self):
        """Test that merge preserves order"""
        base = ["a", "b"]
        explicit = ["c", "d"]
        inferred = ["e", "f"]
        result = self.converter.merge_tags(base, explicit, inferred)
        self.assertEqual(result, ["a", "b", "c", "d", "e", "f"])
    
    def test_merge_removes_duplicates(self):
        """Test that merge removes duplicates"""
        result = self.converter.merge_tags(["a", "b"], ["b", "c"], ["c", "d"])
        self.assertEqual(result, ["a", "b", "c", "d"])
    
    def test_merge_empty_lists(self):
        """Test merging with empty lists"""
        result = self.converter.merge_tags([], ["a", "b"], [])
        self.assertEqual(result, ["a", "b"])
    
    def test_merge_none_values(self):
        """Test merging with None values"""
        result = self.converter.merge_tags(["a", None, "b"], ["c"])
        self.assertEqual(result, ["a", "b", "c"])
    
    def test_merge_single_list(self):
        """Test merging single list"""
        result = self.converter.merge_tags(["a", "b", "c"])
        self.assertEqual(result, ["a", "b", "c"])


class TestImagePathGeneration(unittest.TestCase):
    """Test image path generation"""
    
    def setUp(self):
        self.converter = ExcelToJsonConverter('dummy.xlsx', config)
    
    def test_basic_generation(self):
        """Test basic image path generation"""
        path = self.converter.generate_image_path("Build a CRUD App")
        self.assertEqual(path, "./img/build-a-crud-app.png")
    
    def test_special_characters_removed(self):
        """Test that special characters are removed"""
        path = self.converter.generate_image_path("AI & ML Guide!")
        self.assertEqual(path, "./img/ai-ml-guide.png")
    
    def test_length_limit(self):
        """Test length limit is enforced"""
        long_title = "A" * 100
        path = self.converter.generate_image_path(long_title)
        # ./img/ (6) + 50 chars + .png (4) = 60 max
        self.assertLessEqual(len(path), 60)
        self.assertTrue(path.startswith("./img/"))
        self.assertTrue(path.endswith(".png"))
    
    def test_multiple_spaces(self):
        """Test handling of multiple spaces"""
        path = self.converter.generate_image_path("Test   Multiple    Spaces")
        self.assertEqual(path, "./img/test-multiple-spaces.png")
    
    def test_case_conversion(self):
        """Test lowercase conversion"""
        path = self.converter.generate_image_path("UPPERCASE TITLE")
        self.assertEqual(path, "./img/uppercase-title.png")


class TestDateParsing(unittest.TestCase):
    """Test date parsing functionality"""
    
    def setUp(self):
        self.converter = ExcelToJsonConverter('dummy.xlsx', config)
    
    def test_iso_format(self):
        """Test ISO date format"""
        self.assertEqual(self.converter.parse_date("2025-11-25"), "2025-11-25")
    
    def test_us_format(self):
        """Test US date format"""
        self.assertEqual(self.converter.parse_date("11/25/2025"), "2025-11-25")
    
    def test_european_format(self):
        """Test European date format"""
        result = self.converter.parse_date("25/11/2025")
        # Could be parsed as either format, just check it's valid
        self.assertIsNotNone(result)
        self.assertRegex(result, r'\d{4}-\d{2}-\d{2}')
    
    def test_datetime_object(self):
        """Test datetime object"""
        dt = datetime(2025, 11, 25)
        self.assertEqual(self.converter.parse_date(dt), "2025-11-25")
    
    def test_invalid_date(self):
        """Test invalid date"""
        self.assertIsNone(self.converter.parse_date("invalid"))
        self.assertIsNone(self.converter.parse_date(""))
        self.assertIsNone(self.converter.parse_date(None))


class TestTextCleaning(unittest.TestCase):
    """Test text cleaning functionality"""
    
    def setUp(self):
        self.converter = ExcelToJsonConverter('dummy.xlsx', config)
    
    def test_clean_text_basic(self):
        """Test basic text cleaning"""
        self.assertEqual(self.converter.clean_text("  Hello  "), "Hello")
        self.assertEqual(self.converter.clean_text("Test"), "Test")
    
    def test_clean_text_none(self):
        """Test cleaning None values"""
        self.assertIsNone(self.converter.clean_text(None))
    
    def test_clean_text_empty(self):
        """Test cleaning empty strings"""
        self.assertIsNone(self.converter.clean_text(""))
        self.assertIsNone(self.converter.clean_text("   "))
    
    def test_clean_text_nan(self):
        """Test cleaning NaN strings"""
        self.assertIsNone(self.converter.clean_text("nan"))
        self.assertIsNone(self.converter.clean_text("NaN"))


class TestValidation(unittest.TestCase):
    """Test entry validation"""
    
    def setUp(self):
        self.converter = ExcelToJsonConverter('dummy.xlsx', config)
    
    def test_valid_entry(self):
        """Test validation of valid entry"""
        entry = {
            "title": "Test Title",
            "website": "https://example.com",
            "source": "https://example.com",
            "tags": ["test", "example"],
            "image": "./img/test.png",
            "description": "Test description"
        }
        is_valid, errors = self.converter.validate_entry(entry)
        self.assertTrue(is_valid)
        self.assertEqual(len(errors), 0)
    
    def test_valid_entry_empty_description(self):
        """Test validation with empty description (allowed)"""
        entry = {
            "title": "Test Title",
            "website": "https://example.com",
            "source": "https://example.com",
            "tags": ["test"],
            "image": "./img/test.png",
            "description": ""
        }
        is_valid, errors = self.converter.validate_entry(entry)
        self.assertTrue(is_valid)
    
    def test_missing_required_field(self):
        """Test validation with missing required fields"""
        entry = {"title": "Test"}
        is_valid, errors = self.converter.validate_entry(entry)
        self.assertFalse(is_valid)
        self.assertGreater(len(errors), 0)
    
    def test_invalid_url_scheme(self):
        """Test validation with invalid URL scheme"""
        entry = {
            "title": "Test",
            "website": "ftp://example.com",
            "source": "ftp://example.com",
            "tags": ["test"],
            "image": "./img/test.png",
            "description": "Test"
        }
        is_valid, errors = self.converter.validate_entry(entry)
        self.assertFalse(is_valid)
    
    def test_no_tags(self):
        """Test validation with no tags"""
        entry = {
            "title": "Test",
            "website": "https://example.com",
            "source": "https://example.com",
            "tags": [],
            "image": "./img/test.png",
            "description": "Test"
        }
        is_valid, errors = self.converter.validate_entry(entry)
        self.assertFalse(is_valid)
    
    def test_title_too_long(self):
        """Test validation with title too long"""
        entry = {
            "title": "A" * 300,
            "website": "https://example.com",
            "source": "https://example.com",
            "tags": ["test"],
            "image": "./img/test.png",
            "description": "Test"
        }
        is_valid, errors = self.converter.validate_entry(entry)
        self.assertFalse(is_valid)


class TestTagInference(unittest.TestCase):
    """Test tag inference from content"""
    
    def setUp(self):
        self.converter = ExcelToJsonConverter('dummy.xlsx', config)
    
    def test_infer_from_url_python(self):
        """Test inferring Python from URL"""
        tags = self.converter.infer_tags(
            "Test",
            "https://docs.microsoft.com/python/tutorial",
            ""
        )
        self.assertIn("python", tags)
    
    def test_infer_from_url_flexibleserver(self):
        """Test inferring flexibleserver from URL"""
        tags = self.converter.infer_tags(
            "Test",
            "https://learn.microsoft.com/azure/postgresql/flexible-server/overview",
            ""
        )
        self.assertIn("flexibleserver", tags)
    
    def test_infer_from_title_java(self):
        """Test inferring Java from title"""
        tags = self.converter.infer_tags(
            "Building Java Applications",
            "https://example.com",
            ""
        )
        self.assertIn("java", tags)
    
    def test_infer_from_description_tutorial(self):
        """Test inferring tutorial from description"""
        tags = self.converter.infer_tags(
            "Getting Started",
            "https://example.com",
            "This is a comprehensive tutorial for beginners"
        )
        self.assertIn("tutorial", tags)
    
    def test_infer_multiple_tags(self):
        """Test inferring multiple tags"""
        tags = self.converter.infer_tags(
            "Python Tutorial: How to build apps",
            "https://github.com/example/python-app",
            "A quickstart guide"
        )
        self.assertIn("python", tags)
        self.assertIn("github", tags)
        self.assertIn("tutorial", tags)
        self.assertIn("how-to", tags)
        self.assertIn("quickstart", tags)


class TestTagExtraction(unittest.TestCase):
    """Test tag extraction from rows"""
    
    def setUp(self):
        self.converter = ExcelToJsonConverter('dummy.xlsx', config)
    
    def test_extract_single_tag(self):
        """Test extracting single tag"""
        import pandas as pd
        row = pd.Series({'Tags': 'python'})
        tags = self.converter.extract_tags_from_row(row, ['Tags'])
        self.assertEqual(tags, ['python'])
    
    def test_extract_multiple_tags_comma_separated(self):
        """Test extracting comma-separated tags"""
        import pandas as pd
        row = pd.Series({'Tags': 'python, java, javascript'})
        tags = self.converter.extract_tags_from_row(row, ['Tags'])
        self.assertEqual(set(tags), {'python', 'java', 'javascript'})
    
    def test_extract_tags_with_spaces(self):
        """Test extracting tags with spaces"""
        import pandas as pd
        row = pd.Series({'Tags': 'How To, Best Practice'})
        tags = self.converter.extract_tags_from_row(row, ['Tags'])
        self.assertIn('how-to', tags)
        self.assertIn('best-practice', tags)
    
    def test_extract_from_multiple_columns(self):
        """Test extracting from multiple columns"""
        import pandas as pd
        row = pd.Series({'Tags': 'python', 'Unnamed: 9': 'java', 'Unnamed: 10': 'tutorial'})
        tags = self.converter.extract_tags_from_row(row, ['Tags', 'Unnamed: 9', 'Unnamed: 10'])
        self.assertEqual(set(tags), {'python', 'java', 'tutorial'})


def run_tests():
    """Run all tests"""
    loader = unittest.TestLoader()
    suite = loader.loadTestsFromModule(sys.modules[__name__])
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    return result.wasSuccessful()


if __name__ == '__main__':
    success = run_tests()
    sys.exit(0 if success else 1)

