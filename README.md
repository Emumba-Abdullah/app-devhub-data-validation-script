# Excel to JSON Converter for Dev Hub Content

A robust Python application that converts Excel files containing developer hub content into structured JSON format with comprehensive tag processing, validation, and error handling.

## 📋 Table of Contents

- [Overview](#overview)
- [Features](#features)
- [Installation](#installation)
- [Quick Start](#quick-start)
- [Excel Structure](#excel-structure)
- [Configuration](#configuration)
- [Tag Processing](#tag-processing)
- [Usage](#usage)
- [Output Structure](#output-structure)
- [Validation](#validation)
- [Testing](#testing)
- [Troubleshooting](#troubleshooting)
- [Contributing](#contributing)

## 🎯 Overview

This converter transforms Excel content (learning paths, blogs, app development resources, etc.) into a unified JSON array with enriched metadata and intelligent tag processing. It's designed for developer hub websites where content is managed in Excel for easy editing by non-technical users, and JSON is consumed by frontend applications.

## ✨ Features

- **Multi-sheet Processing**: Handles different content types (Learning Paths, Blogs, App Dev, AI, Analytics, Samples)
- **Intelligent Tag Processing**:
  - Automatic tag normalization
  - Tag inference from URLs and content
  - Multi-source tag merging
- **Comprehensive Validation**: Entry-level and output-level validation
- **Detailed Reporting**: Statistics, validation reports, and conversion logs
- **Error Recovery**: Continues processing even if some rows fail
- **Production-Ready**: Robust error handling and logging

## 🚀 Installation

### Prerequisites

- Python 3.8 or higher
- pip (Python package installer)

### Install Dependencies

```bash
pip install -r requirements.txt
```

This will install:

- `pandas` - Excel file reading and data manipulation
- `openpyxl` - Excel file support (.xlsx)
- `jsonschema` - JSON validation

## 🏃 Quick Start

1. **Place your Excel file** in the project directory (or specify path with `--input`)

2. **Run the converter**:

   ```bash
   python excel_to_json_converter.py
   ```

3. **Check the output** in the `output/` directory:
   - `templates.json` - Converted JSON data
   - `statistics.json` - Conversion statistics
   - `validation_report.txt` - Validation results
   - `converter.log` - Detailed logs

## 📊 Excel Structure

### Supported Sheets

#### 1. Learning Path

- **Purpose**: Sequential learning content with tile numbers
- **Columns**:
  - `Learning Path Title` - Groups cards
  - `No.` - Sequential number (not used)
  - `Card title` - Entry title (REQUIRED)
  - `Link` - URL (REQUIRED)
  - `Description` - Detailed description
  - `Tags` + `Unnamed: 9-19` - Tag columns

**Special Behavior**:

- Auto-adds `learning-path` tag
- Auto-adds normalized learning path title as tag
- Auto-adds `flexibleserver` tag
- Assigns sequential `tileNumber` within each group

#### 2-4. App Dev, AI, Analytics

- **Purpose**: Content resources
- **Columns**:
  - `Topic Area` - Category (for context)
  - `Title` - Entry title (REQUIRED)
  - `Link` - URL (REQUIRED)
  - `Description` - Detailed description
  - `Priority/Importance` - P0, P1, P2, etc.
  - `Last Updated Date` - Date field
  - `Tags` + `Unnamed: 9-19` - Tag columns

**Auto-added Tags**:

- App Dev → `app-dev`
- AI → `genai`
- Analytics → `analytics`

#### 5. Blogs

- **Purpose**: Blog content
- **Columns**: Same as content sheets, plus:
  - `Featured` - If "Yes", adds "featured" tag
- **Auto-added Tags**: `blog`

#### 6. Samples

- **Purpose**: Code samples
- **Columns**: Same as content sheets
- **Auto-added Tags**: `sample`

## ⚙️ Configuration

Edit `config.py` to customize:

### File Paths

```python
INPUT_FILE = "app-dev-hub-v5.xlsx"
OUTPUT_DIR = "output"
OUTPUT_FILE = f"{OUTPUT_DIR}/templates.json"
```

### Sheet Configuration

```python
SHEETS_CONFIG = {
    'Learning Path': {
        'type': 'learning_path',
        'base_tags': ['learning-path'],
        'default_tags': ['flexibleserver'],
        'has_tile_numbers': True,
    },
    # ... more sheets
}
```

### Tag Inference

```python
TAG_INFERENCE = {
    'enabled': True,
    'url_patterns': {
        'postgresql/flexible-server': 'flexibleserver',
        '/python': 'python',
        # ... more patterns
    },
    'title_patterns': {
        'python': 'python',
        'tutorial': 'tutorial',
        # ... more patterns
    }
}
```

### Validation Rules

```python
VALIDATION = {
    'required_fields': ['title', 'website', 'source', 'tags', 'image', 'description'],
    'url_schemes': ['http://', 'https://'],
    'min_tags': 1,
    'max_title_length': 200,
    'max_description_length': 1000,
}
```

## 🏷️ Tag Processing

### Tag Sources (Merged in Order)

1. **Base Tags**: From sheet type (e.g., `app-dev`, `genai`, `blog`)
2. **Explicit Tags**: From Excel tag columns
3. **Inferred Tags**: From URL and content analysis

### Tag Normalization

Tags are automatically normalized:

- Convert to lowercase
- Replace spaces with hyphens
- Remove special characters
- Trim leading/trailing hyphens

**Examples**:

- "App Dev" → "app-dev"
- "How To" → "how-to"
- "Building GenAI Apps" → "building-genai-apps"

### Tag Inference

The converter automatically infers tags from:

**URL Patterns**:

- `postgresql/flexible-server` → `flexibleserver`
- `github.com` → `github`
- `/python` → `python`

**Content Keywords**:

- "tutorial" → `tutorial`
- "how to" → `how-to`
- "quickstart" → `quickstart`
- "python", "java", etc. → language tags

## 💻 Usage

### Basic Usage

```bash
python excel_to_json_converter.py
```

### Custom Input/Output

```bash
python excel_to_json_converter.py --input myfile.xlsx --output result.json
```

### Verbose Mode (for Debugging)

```bash
python excel_to_json_converter.py --verbose
```

### Disable Tag Inference

```bash
python excel_to_json_converter.py --no-inference
```

### Validate Existing Output

```bash
python excel_to_json_converter.py --validate-only --output templates.json
```

### Command Line Arguments

| Argument          | Description                      | Default                 |
| ----------------- | -------------------------------- | ----------------------- |
| `--input`         | Input Excel file path            | `app-dev-hub-v5.xlsx`   |
| `--output`        | Output JSON file path            | `output/templates.json` |
| `--validate-only` | Only validate without converting | `False`                 |
| `--verbose`       | Enable verbose logging           | `False`                 |
| `--no-inference`  | Disable tag inference            | `False`                 |

## 📤 Output Structure

### JSON Format

Each entry in the output JSON array has this structure:

```json
{
  "title": "Build a CRUD app with Azure Database for PostgreSQL",
  "website": "https://learn.microsoft.com/azure/postgresql/flexible-server/connect-python",
  "source": "https://learn.microsoft.com/azure/postgresql/flexible-server/connect-python",
  "tags": [
    "learning-path",
    "developing-core-applications",
    "flexibleserver",
    "python",
    "how-to"
  ],
  "image": "./img/build-a-crud-app-with-azure-database-for-postgresq.png",
  "description": "Learn how to build a simple Python app...",
  "tileNumber": 2,
  "priority": "P0",
  "date": "2025-11-25"
}
```

### Required Fields

- `title` - Entry title
- `website` - URL to resource
- `source` - Same as website
- `tags` - Array of tags (minimum 1)
- `image` - Generated image path
- `description` - Description (can be empty string)

### Optional Fields

- `tileNumber` - Sequential number (Learning Paths only)
- `priority` - P0, P1, P2, etc.
- `date` - Last updated date (YYYY-MM-DD format)

### Image Path Generation

Image paths are auto-generated from titles:

```
"Build a CRUD App" → "./img/build-a-crud-app.png"
"AI & ML Guide!" → "./img/ai-ml-guide.png"
```

## ✅ Validation

### Entry-Level Validation

Each entry is validated for:

- All required fields present
- Valid URL format (http:// or https://)
- At least 1 tag
- Title ≤ 200 characters
- Description ≤ 1000 characters

### Output-Level Validation

The entire output is validated for:

- Duplicate titles (logged as warnings)
- All entries valid
- Proper JSON structure

### Validation Report

The `validation_report.txt` file contains:

- Total entries count
- Valid vs. invalid entries
- List of errors
- List of warnings

## 🧪 Testing

### Run All Tests

```bash
python tests/test_converter.py
```

### Test Coverage

The test suite includes:

- Tag normalization tests
- Tag merging tests
- Image path generation tests
- Date parsing tests
- Text cleaning tests
- Entry validation tests
- Tag inference tests
- Tag extraction tests

## 🔧 Troubleshooting

### Common Issues

#### "Input file not found"

- Ensure the Excel file exists in the specified location
- Check the filename in `config.py` matches your file

#### "Sheet not found"

- Verify your Excel file has the expected sheet names
- Update `SHEETS_CONFIG` in `config.py` to match your sheets

#### "Missing required field"

- Check that Title and Link columns have values
- Empty rows are automatically skipped

#### "Invalid URL scheme"

- URLs must start with `http://` or `https://`
- Check for typos in the Link column

#### "No tags found"

- Ensure tag columns contain data
- Check if tag inference is enabled
- Verify base tags are configured for the sheet

### Debug Mode

Enable verbose logging to see detailed processing information:

```bash
python excel_to_json_converter.py --verbose
```

Check the log file for details:

```
output/converter.log
```

## 📈 Statistics

The converter generates comprehensive statistics including:

- Total entries processed and output
- Entries by sheet
- Skip reasons breakdown
- Tag statistics (total, unique, top tags)
- Field coverage (priority, date, tileNumber)
- Validation results

Example:

```json
{
  "conversion_date": "2025-11-25T10:30:00",
  "total_entries_output": 106,
  "entries_by_sheet": {
    "Learning Path": 23,
    "App Dev": 34,
    "AI": 41
  },
  "tag_statistics": {
    "unique_tags": 48,
    "top_tags": [
      { "tag": "flexibleserver", "count": 104 },
      { "tag": "how-to", "count": 60 }
    ]
  }
}
```

## 🤝 Contributing

### Code Style

- Follow PEP 8 style guide
- Add docstrings to all functions
- Write unit tests for new features

### Adding New Features

1. Update `config.py` with new settings
2. Implement feature in `excel_to_json_converter.py`
3. Add tests in `tests/test_converter.py`
4. Update this README

### Reporting Issues

When reporting issues, include:

- Python version
- Error messages
- Sample Excel data (if possible)
- Steps to reproduce

## 📝 License

This project is designed for internal use in developer hub content management.

## 🙏 Acknowledgments

Built for converting Excel-based content management to JSON format for modern web applications.

---

**Need Help?** Check the troubleshooting section or review the conversion logs in `output/converter.log`.
