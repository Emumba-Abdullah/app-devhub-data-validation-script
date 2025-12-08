"""
Excel to JSON Converter for Dev Hub Content

This script converts Excel content to structured JSON format with comprehensive
tag processing, validation, and error handling.
"""

import json
import logging
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Optional, Tuple, List, Dict
from collections import Counter

import pandas as pd

import config


class ExcelToJsonConverter:
    """
    Main converter class with comprehensive error handling
    """

    def __init__(self, excel_file: str, cfg: dict = None):
        """Initialize converter with configuration"""
        self.excel_file = Path(excel_file)
        self.config = cfg or config
        self.json_output = []
        self.entries_by_link = {}  # Track entries by link for merging
        self.learning_path_data = {}  # Track LP metadata by link
        self.statistics = {
            "total_processed": 0,
            "successful": 0,
            "skipped": 0,
            "errors": 0,
            "warnings": [],
            "entries_by_sheet": {},
            "skip_reasons": {
                "missing_link": 0,
                "missing_title": 0,
                "empty_row": 0,
            },
        }
        self.seen_titles = set()
        self.all_tags = []
        self.logger = self._setup_logger()

    def _setup_logger(self) -> logging.Logger:
        """Configure logging"""
        # Create output directory if it doesn't exist
        output_dir = Path(self.config.OUTPUT_DIR)
        output_dir.mkdir(exist_ok=True)

        # Configure logger
        logger = logging.getLogger("ExcelToJsonConverter")
        logger.setLevel(getattr(logging, self.config.LOGGING["level"]))

        # Console handler
        console_handler = logging.StreamHandler()
        console_handler.setLevel(logging.INFO)
        console_formatter = logging.Formatter(self.config.LOGGING["format"])
        console_handler.setFormatter(console_formatter)

        # File handler
        file_handler = logging.FileHandler(
            self.config.LOGGING["file"], mode="w", encoding="utf-8"
        )
        file_handler.setLevel(logging.DEBUG)
        file_formatter = logging.Formatter(self.config.LOGGING["format"])
        file_handler.setFormatter(file_formatter)

        logger.addHandler(console_handler)
        logger.addHandler(file_handler)

        return logger

    def validate_input_file(self) -> bool:
        """Validate Excel file exists and is readable"""
        if not self.excel_file.exists():
            self.logger.error(f"Input file not found: {self.excel_file}")
            return False

        if not self.excel_file.is_file():
            self.logger.error(f"Input path is not a file: {self.excel_file}")
            return False

        try:
            # Try to read the file
            pd.ExcelFile(self.excel_file)
            self.logger.info(f"Input file validated: {self.excel_file}")
            return True
        except Exception as e:
            self.logger.error(f"Cannot read Excel file: {e}")
            return False

    def clean_text(self, text: Any) -> Optional[str]:
        """Clean and normalize text"""
        if text is None or pd.isna(text):
            return None

        text = str(text).strip()

        # Remove zero-width characters
        text = re.sub(r"[\u200b-\u200d\ufeff]", "", text)

        # Check for empty or 'nan' strings
        if not text or text.lower() == "nan":
            return None

        return text

    def normalize_tag(self, tag: str) -> Optional[str]:
        """
        Normalize tag format:
        1. Convert to lowercase
        2. Strip whitespace
        3. Replace spaces with hyphens
        4. Remove special characters except hyphens
        5. Remove leading/trailing hyphens
        6. Replace multiple consecutive hyphens with single hyphen
        """
        if not tag:
            return None

        tag = str(tag).strip().lower()
        tag = re.sub(r"\s+", "-", tag)
        tag = re.sub(r"[^\w-]", "", tag)
        tag = re.sub(r"-+", "-", tag)  # Replace multiple hyphens with single hyphen
        tag = tag.strip("-")

        return tag if tag else None

    def generate_image_path(self, title: str) -> str:
        """
        Generate image path from title:
        1. Convert to lowercase
        2. Remove special characters (keep alphanumeric, spaces, hyphens)
        3. Replace spaces with hyphens
        4. Limit to 50 characters
        5. Add prefix and extension
        """
        clean_title = re.sub(r"[^\w\s-]", "", title.lower())
        clean_title = re.sub(r"\s+", "-", clean_title)
        clean_title = clean_title[:50].strip("-")
        return f"./img/{clean_title}.png"

    def parse_date(self, date_value: Any) -> Optional[str]:
        """
        Parse date from various formats:
        - Excel datetime objects
        - ISO strings (YYYY-MM-DD)
        - US format (MM/DD/YYYY)
        - European format (DD/MM/YYYY)

        Return: YYYY-MM-DD or None
        """
        if pd.isna(date_value):
            return None

        if isinstance(date_value, datetime):
            return date_value.strftime("%Y-%m-%d")

        if isinstance(date_value, pd.Timestamp):
            return date_value.strftime("%Y-%m-%d")

        # Try multiple formats
        formats = [
            "%Y-%m-%d",
            "%m/%d/%Y",
            "%d/%m/%Y",
            "%Y/%m/%d",
            "%d-%m-%Y",
            "%m-%d-%Y",
        ]
        for fmt in formats:
            try:
                parsed = datetime.strptime(str(date_value).split()[0], fmt)
                return parsed.strftime("%Y-%m-%d")
            except:
                continue

        self.logger.debug(f"Could not parse date: {date_value}")
        return None

    def extract_tags_from_row(
        self, row: pd.Series, tag_columns: List[str]
    ) -> List[str]:
        """Extract all tags from row"""
        tags = []

        for col in tag_columns:
            if col not in row:
                continue

            tag_value = self.clean_text(row[col])
            if not tag_value:
                continue

            # Split by comma or semicolon if multiple tags in one cell
            if ("," in tag_value) or (";" in tag_value):
                # Use regex split to handle both delimiters and mixed usage
                parts = re.split(r"[;,]", tag_value)
                split_tags = [t.strip() for t in parts if t.strip()]
                for tag in split_tags:
                    normalized = self.normalize_tag(tag)
                    if normalized:
                        tags.append(normalized)
            else:
                normalized = self.normalize_tag(tag_value)
                if normalized:
                    tags.append(normalized)

        return tags

    def infer_tags(self, title: str, link: str, description: str) -> List[str]:
        """Infer tags from content"""
        if not self.config.TAG_INFERENCE["enabled"]:
            return []

        inferred = []

        # Check URL patterns
        for pattern, tag in self.config.TAG_INFERENCE["url_patterns"].items():
            if pattern.lower() in link.lower():
                inferred.append(tag)

        # Check title and description patterns
        content = f"{title} {description}".lower()
        for pattern, tag in self.config.TAG_INFERENCE["title_patterns"].items():
            if pattern.lower() in content:
                inferred.append(tag)

        return inferred

    def merge_tags(self, *tag_lists) -> List[str]:
        """
        Merge multiple tag lists:
        1. Preserve order: base tags first, then explicit, then inferred
        2. Remove duplicates (case-sensitive after normalization)
        3. Keep first occurrence of each tag
        """
        seen = set()
        merged = []

        for tag_list in tag_lists:
            if tag_list:
                for tag in tag_list:
                    if tag and tag not in seen:
                        seen.add(tag)
                        merged.append(tag)

        return merged

    def find_tag_columns(self, df: pd.DataFrame) -> List[str]:
        """Find all columns that contain tags"""
        tag_columns = []

        # Add explicit 'Tags' column if it exists
        if "Tags" in df.columns:
            tag_columns.append("Tags")

        # Add all 'Unnamed' columns that have non-null values
        for col in df.columns:
            if "Unnamed" in str(col):
                if df[col].notna().any():
                    tag_columns.append(col)

        return tag_columns

    def process_learning_path(self, sheet_name: str):
        """Process Learning Path sheet and store metadata by link"""
        try:
            df = pd.read_excel(self.excel_file, sheet_name=sheet_name)

            if df.empty:
                self.logger.info(f"Sheet '{sheet_name}' is empty")
                return

            self.logger.info(f"Processing sheet: {sheet_name}")

            # Initialize counters
            current_lp_title = None
            current_lp_description = None
            current_lp_tag = None
            tile_counter = 0
            sheet_count = 0

            # Find tag columns
            tag_columns = self.find_tag_columns(df)
            self.logger.debug(f"Tag columns found: {tag_columns}")

            for idx, row in df.iterrows():
                self.statistics["total_processed"] += 1

                try:
                    # Check if this starts a new learning path section (Learning Path Title column)
                    lp_section_title = self.clean_text(row.get("Learning Path Title"))

                    if lp_section_title:
                        current_lp_tag = self.normalize_tag(lp_section_title)
                        tile_counter = 0
                        self.logger.debug(
                            f"New learning path section: {lp_section_title} (tag: {current_lp_tag})"
                        )

                    # Extract required fields
                    # Card title = learningPathTitle, Description = learningPathDescription
                    lp_title = self.clean_text(row.get("Card title"))
                    link = self.clean_text(row.get("Link"))
                    lp_description = self.clean_text(row.get("Description"))

                    # Skip if missing link
                    if not link:
                        self.statistics["skip_reasons"]["missing_link"] += 1
                        self.statistics["skipped"] += 1
                        continue

                    # Skip if no card title (required for LP entry)
                    if not lp_title:
                        self.statistics["skip_reasons"]["missing_title"] += 1
                        self.statistics["skipped"] += 1
                        continue

                    # Read tile number from 'No.' column; do not assign if empty
                    raw_no = self.clean_text(row.get("No."))
                    tile_number = None
                    if raw_no:
                        try:
                            tile_number = int(str(raw_no).strip())
                        except Exception:
                            # Fallback: sequential counter if numeric parsing fails
                            tile_counter += 1
                            tile_number = tile_counter
                    else:
                        # Keep counter for statistics, but do not set tileNumber on entries
                        tile_counter += 1

                    # Store learning path metadata for this link
                    lp_meta = {
                        "learningPathTitle": lp_title,
                        "learningPathDescription": lp_description or "",
                        "learningPathTag": current_lp_tag,
                        # Only include tileNumber when 'No.' has a value
                        **(
                            {"tileNumber": tile_number}
                            if tile_number is not None
                            else {}
                        ),
                    }
                    self.learning_path_data[link] = lp_meta

                    # Check if the 'Featured' column is 'Yes'
                    is_featured = str(row.get("Featured", "")).strip().lower() == "yes"

                    # Build base tags
                    base_tags = ["learning-path"]
                    if current_lp_tag:
                        base_tags.append(current_lp_tag)
                    base_tags.append("flexibleserver")  # Default tag for learning paths

                    # Add 'featured' tag if applicable
                    if is_featured:
                        base_tags.append("featured")

                    # Extract explicit tags
                    explicit_tags = self.extract_tags_from_row(row, tag_columns)

                    # Infer tags using LP title and description
                    inferred_tags = self.infer_tags(
                        lp_title, link, lp_description or ""
                    )

                    # Merge all tags
                    all_tags = self.merge_tags(base_tags, explicit_tags, inferred_tags)

                    # Create or update entry by link
                    if link in self.entries_by_link:
                        # Entry already exists from another tab, update it with LP metadata
                        existing_entry = self.entries_by_link[link]
                        # Merge tags (including featured if applicable)
                        existing_tags = existing_entry.get("tags", [])
                        existing_entry["tags"] = self.merge_tags(
                            existing_tags, all_tags
                        )
                        # Add LP metadata (always set/update when processing LP sheet)
                        existing_entry["learningPathTitle"] = lp_title
                        existing_entry["learningPathDescription"] = (
                            lp_description or existing_entry.get("description", "")
                        )
                        if tile_number is not None:
                            existing_entry["tileNumber"] = tile_number
                    else:
                        # Create new entry (LP-only entry)
                        # For LP-only entries: title = learningPathTitle, description = learningPathDescription
                        entry = {
                            "title": lp_title,
                            "website": link,
                            "source": link,
                            "tags": all_tags,
                            "image": self.generate_image_path(lp_title),
                            "description": lp_description or "",
                        }

                        # Add learning path metadata
                        entry["learningPathTitle"] = lp_title
                        entry["learningPathDescription"] = lp_description or ""
                        if tile_number is not None:
                            entry["tileNumber"] = tile_number

                        # Validate and store
                        is_valid, errors = self.validate_entry(entry)
                        if is_valid:
                            self.entries_by_link[link] = entry
                            self.all_tags.extend(all_tags)
                            sheet_count += 1
                        else:
                            self.logger.error(
                                f"Entry validation failed for '{lp_title}': {errors}"
                            )
                            self.statistics["errors"] += 1

                except Exception as row_error:
                    self.logger.warning(
                        f"Error processing row {idx} in sheet '{sheet_name}': {row_error}"
                    )
                    self.statistics["errors"] += 1
                    continue

            self.statistics["entries_by_sheet"][sheet_name] = sheet_count
            self.logger.info(f"Processed {sheet_count} entries from '{sheet_name}'")

        except Exception as sheet_error:
            self.logger.error(f"Error processing sheet '{sheet_name}': {sheet_error}")
            raise

    def process_content_sheet(self, sheet_name: str, sheet_config: Dict):
        """Process content sheets (App Dev, AI, Analytics, Samples)"""
        try:
            df = pd.read_excel(self.excel_file, sheet_name=sheet_name)

            if df.empty:
                self.logger.info(f"Sheet '{sheet_name}' is empty")
                return

            self.logger.info(f"Processing sheet: {sheet_name}")

            sheet_count = 0

            # Find tag columns
            tag_columns = self.find_tag_columns(df)
            self.logger.debug(f"Tag columns found: {tag_columns}")

            for idx, row in df.iterrows():
                self.statistics["total_processed"] += 1

                try:
                    # Extract required fields
                    title = self.clean_text(row.get("Title"))
                    link = self.clean_text(row.get("Link"))
                    description = self.clean_text(row.get("Description"))

                    # Skip if missing required fields
                    if not title:
                        self.statistics["skip_reasons"]["missing_title"] += 1
                        self.statistics["skipped"] += 1
                        continue

                    if not link:
                        self.logger.warning(
                            f"Skipping row {idx}: '{title}' - Missing link"
                        )
                        self.statistics["skip_reasons"]["missing_link"] += 1
                        self.statistics["skipped"] += 1
                        continue

                    # Check if the 'Featured' column is 'Yes'
                    is_featured = str(row.get("Featured", "")).strip().lower() == "yes"

                    # Build base tags: do not auto-add sheet name tags
                    base_tags = []
                    if is_featured:
                        base_tags.append("featured")

                    # Extract explicit tags
                    explicit_tags = self.extract_tags_from_row(row, tag_columns)

                    # Infer tags
                    inferred_tags = self.infer_tags(title, link, description or "")

                    # Check if this link exists in learning path data
                    lp_data = self.learning_path_data.get(link)

                    # If exists in entries already, merge with it
                    if link in self.entries_by_link:
                        # Entry already exists (probably from Learning Path), update it
                        existing_entry = self.entries_by_link[link]

                        # Merge tags (add this tab's implicit tags)
                        existing_tags = existing_entry.get("tags", [])
                        all_tags = self.merge_tags(
                            existing_tags, base_tags, explicit_tags, inferred_tags
                        )
                        existing_entry["tags"] = all_tags
                        self.all_tags.extend(base_tags + explicit_tags + inferred_tags)

                        # Update title and description from non-LP sheet (this takes precedence)
                        if title:
                            existing_entry["title"] = title
                        if description:
                            existing_entry["description"] = description
                            # If LP description is empty but we have description here, use it
                            if (
                                "learningPathDescription" in existing_entry
                                and not existing_entry["learningPathDescription"]
                            ):
                                existing_entry["learningPathDescription"] = description

                        # Add priority if present
                        priority = self.clean_text(row.get("Priority/Importance"))
                        if priority:
                            priority = priority.upper().strip()
                            if re.match(r"^P\d+$", priority):
                                existing_entry["priority"] = priority

                        # Add date if present
                        date_value = row.get("Last Updated Date")
                        parsed_date = self.parse_date(date_value)
                        if parsed_date:
                            existing_entry["date"] = parsed_date

                        sheet_count += 1
                    else:
                        # New entry not in Learning Path
                        all_tags = self.merge_tags(
                            base_tags, explicit_tags, inferred_tags
                        )

                        # Create entry
                        entry = {
                            "title": title,
                            "website": link,
                            "source": link,
                            "tags": all_tags,
                            "image": self.generate_image_path(title),
                            "description": description or "",
                        }

                        # Add learning path metadata if this link was in LP tab
                        if lp_data:
                            entry["learningPathTitle"] = lp_data["learningPathTitle"]
                            # Use LP description if available, otherwise fall back to entry description
                            lp_desc = lp_data.get("learningPathDescription", "")
                            entry["learningPathDescription"] = (
                                lp_desc if lp_desc else entry["description"]
                            )
                            if "tileNumber" in lp_data:
                                entry["tileNumber"] = lp_data["tileNumber"]
                            # Add learning-path tag if not already present
                            if "learning-path" not in entry["tags"]:
                                entry["tags"] = self.merge_tags(
                                    ["learning-path"], entry["tags"]
                                )
                            if (
                                lp_data.get("learningPathTag")
                                and lp_data["learningPathTag"] not in entry["tags"]
                            ):
                                entry["tags"] = self.merge_tags(
                                    entry["tags"], [lp_data["learningPathTag"]]
                                )

                        # Add optional fields
                        priority = self.clean_text(row.get("Priority/Importance"))
                        if priority:
                            priority = priority.upper().strip()
                            if re.match(r"^P\d+$", priority):
                                entry["priority"] = priority
                            else:
                                self.logger.debug(
                                    f"Invalid priority format: {priority}"
                                )

                        date_value = row.get("Last Updated Date")
                        parsed_date = self.parse_date(date_value)
                        if parsed_date:
                            entry["date"] = parsed_date

                        # Validate and add
                        is_valid, errors = self.validate_entry(entry)
                        if is_valid:
                            self.entries_by_link[link] = entry
                            self.all_tags.extend(all_tags)
                            sheet_count += 1
                        else:
                            self.logger.error(
                                f"Entry validation failed for '{title}': {errors}"
                            )
                            self.statistics["errors"] += 1

                except Exception as row_error:
                    self.logger.warning(
                        f"Error processing row {idx} in sheet '{sheet_name}': {row_error}"
                    )
                    self.statistics["errors"] += 1
                    continue

            self.statistics["entries_by_sheet"][sheet_name] = sheet_count
            self.logger.info(f"Processed {sheet_count} entries from '{sheet_name}'")

        except Exception as sheet_error:
            self.logger.error(f"Error processing sheet '{sheet_name}': {sheet_error}")
            # Don't raise - continue with other sheets

    def process_blogs_sheet(self, sheet_name: str, sheet_config: Dict):
        """Process Blogs sheet with featured handling"""
        try:
            df = pd.read_excel(self.excel_file, sheet_name=sheet_name)

            if df.empty:
                self.logger.info(f"Sheet '{sheet_name}' is empty")
                return

            self.logger.info(f"Processing sheet: {sheet_name}")

            sheet_count = 0

            # Find tag columns
            tag_columns = self.find_tag_columns(df)
            self.logger.debug(f"Tag columns found: {tag_columns}")

            for idx, row in df.iterrows():
                self.statistics["total_processed"] += 1

                try:
                    # Extract required fields
                    title = self.clean_text(row.get("Title"))
                    link = self.clean_text(row.get("Link"))
                    description = self.clean_text(row.get("Description"))

                    # Skip if missing required fields
                    if not title:
                        self.statistics["skip_reasons"]["missing_title"] += 1
                        self.statistics["skipped"] += 1
                        continue

                    if not link:
                        self.logger.warning(
                            f"Skipping row {idx}: '{title}' - Missing link"
                        )
                        self.statistics["skip_reasons"]["missing_link"] += 1
                        self.statistics["skipped"] += 1
                        continue

                    # Check if the 'Featured' column is 'Yes'
                    is_featured = str(row.get("Featured", "")).strip().lower() == "yes"

                    # Build base tags: do not auto-add sheet name tags
                    base_tags = []
                    if is_featured:
                        base_tags.append("featured")

                    # Extract explicit tags
                    explicit_tags = self.extract_tags_from_row(row, tag_columns)

                    # Infer tags
                    inferred_tags = self.infer_tags(title, link, description or "")

                    # Check if this link exists in learning path data
                    lp_data = self.learning_path_data.get(link)

                    # If exists in entries already, merge with it
                    if link in self.entries_by_link:
                        # Entry already exists (probably from Learning Path), update it
                        existing_entry = self.entries_by_link[link]

                        # Merge tags (add this tab's implicit tags)
                        existing_tags = existing_entry.get("tags", [])
                        all_tags = self.merge_tags(
                            existing_tags, base_tags, explicit_tags, inferred_tags
                        )
                        existing_entry["tags"] = all_tags
                        self.all_tags.extend(base_tags + explicit_tags + inferred_tags)

                        # Update title and description from non-LP sheet (this takes precedence)
                        if title:
                            existing_entry["title"] = title
                        if description:
                            existing_entry["description"] = description
                            # If LP description is empty but we have description here, use it
                            if (
                                "learningPathDescription" in existing_entry
                                and not existing_entry["learningPathDescription"]
                            ):
                                existing_entry["learningPathDescription"] = description

                        # Add priority if present
                        priority = self.clean_text(row.get("Priority/Importance"))
                        if priority:
                            priority = priority.upper().strip()
                            if re.match(r"^P\d+$", priority):
                                existing_entry["priority"] = priority

                        # Add date if present
                        date_value = row.get("Last Updated Date")
                        parsed_date = self.parse_date(date_value)
                        if parsed_date:
                            existing_entry["date"] = parsed_date

                        sheet_count += 1
                    else:
                        # New entry not in Learning Path
                        all_tags = self.merge_tags(
                            base_tags, explicit_tags, inferred_tags
                        )

                        # Create entry
                        entry = {
                            "title": title,
                            "website": link,
                            "source": link,
                            "tags": all_tags,
                            "image": self.generate_image_path(title),
                            "description": description or "",
                        }

                        # Add learning path metadata if this link was in LP tab
                        if lp_data:
                            entry["learningPathTitle"] = lp_data["learningPathTitle"]
                            # Use LP description if available, otherwise fall back to entry description
                            lp_desc = lp_data.get("learningPathDescription", "")
                            entry["learningPathDescription"] = (
                                lp_desc if lp_desc else entry["description"]
                            )
                            if "tileNumber" in lp_data:
                                entry["tileNumber"] = lp_data["tileNumber"]
                            # Add learning-path tag if not already present
                            if "learning-path" not in entry["tags"]:
                                entry["tags"] = self.merge_tags(
                                    ["learning-path"], entry["tags"]
                                )
                            if (
                                lp_data.get("learningPathTag")
                                and lp_data["learningPathTag"] not in entry["tags"]
                            ):
                                entry["tags"] = self.merge_tags(
                                    entry["tags"], [lp_data["learningPathTag"]]
                                )

                        # Add optional fields
                        priority = self.clean_text(row.get("Priority/Importance"))
                        if priority:
                            priority = priority.upper().strip()
                            if re.match(r"^P\d+$", priority):
                                entry["priority"] = priority
                            else:
                                self.logger.debug(
                                    f"Invalid priority format: {priority}"
                                )

                        date_value = row.get("Last Updated Date")
                        parsed_date = self.parse_date(date_value)
                        if parsed_date:
                            entry["date"] = parsed_date

                        # Validate and add
                        is_valid, errors = self.validate_entry(entry)
                        if is_valid:
                            self.entries_by_link[link] = entry
                            self.all_tags.extend(all_tags)
                            sheet_count += 1
                        else:
                            self.logger.error(
                                f"Entry validation failed for '{title}': {errors}"
                            )
                            self.statistics["errors"] += 1

                except Exception as row_error:
                    self.logger.warning(
                        f"Error processing row {idx} in sheet '{sheet_name}': {row_error}"
                    )
                    self.statistics["errors"] += 1
                    continue

            self.statistics["entries_by_sheet"][sheet_name] = sheet_count
            self.logger.info(f"Processed {sheet_count} entries from '{sheet_name}'")

        except Exception as sheet_error:
            self.logger.error(f"Error processing sheet '{sheet_name}': {sheet_error}")
            # Don't raise - continue with other sheets

    def validate_entry(self, entry: Dict) -> Tuple[bool, List[str]]:
        """
        Validate a single JSON entry:
        - Required fields present
        - URL format valid
        - At least 1 tag
        - Reasonable field lengths

        Returns: (is_valid, list_of_errors)
        """
        errors = []

        # Check required fields
        for field in self.config.VALIDATION["required_fields"]:
            if field not in entry:
                errors.append(f"Missing required field: {field}")
            elif entry[field] == "" and field != "description":
                # Description can be empty, but other fields cannot
                errors.append(f"Empty required field: {field}")

        # Validate URL
        if "website" in entry:
            url = entry["website"]
            if not any(
                url.startswith(scheme)
                for scheme in self.config.VALIDATION["url_schemes"]
            ):
                errors.append(f"Invalid URL scheme: {url}")

        # Validate tags
        if "tags" in entry:
            if not isinstance(entry["tags"], list):
                errors.append("Tags must be a list")
            elif len(entry["tags"]) < self.config.VALIDATION["min_tags"]:
                errors.append(
                    f"At least {self.config.VALIDATION['min_tags']} tag required"
                )

        # Validate lengths
        if (
            "title" in entry
            and len(entry["title"]) > self.config.VALIDATION["max_title_length"]
        ):
            errors.append(
                f"Title too long (max {self.config.VALIDATION['max_title_length']} chars)"
            )

        if (
            "description" in entry
            and entry["description"]
            and len(entry["description"])
            > self.config.VALIDATION["max_description_length"]
        ):
            errors.append(
                f"Description too long (max {self.config.VALIDATION['max_description_length']} chars)"
            )

        return len(errors) == 0, errors

    def validate_output(self) -> Dict:
        """
        Validate entire output:
        - No duplicate titles (already tracked in seen_titles)
        - All entries valid
        - Proper JSON structure

        Returns: validation report dict
        """
        report = {
            "total_entries": len(self.json_output),
            "valid_entries": 0,
            "invalid_entries": 0,
            "errors": [],
            "warnings": self.statistics["warnings"].copy(),
        }

        for i, entry in enumerate(self.json_output):
            is_valid, errors = self.validate_entry(entry)
            if is_valid:
                report["valid_entries"] += 1
            else:
                report["invalid_entries"] += 1
                report["errors"].extend(
                    [
                        f"Entry {i} ('{entry.get('title', 'UNKNOWN')}'): {e}"
                        for e in errors
                    ]
                )

        return report

    def generate_statistics(self) -> Dict:
        """Generate conversion statistics"""
        # Count tag occurrences
        tag_counter = Counter(self.all_tags)
        top_tags = [
            {"tag": tag, "count": count} for tag, count in tag_counter.most_common(20)
        ]

        # Count entries with optional fields
        with_priority = sum(1 for entry in self.json_output if "priority" in entry)
        with_date = sum(1 for entry in self.json_output if "date" in entry)
        with_tile_number = sum(1 for entry in self.json_output if "tileNumber" in entry)

        stats = {
            "conversion_date": datetime.now().isoformat(),
            "input_file": str(self.excel_file),
            "total_entries_processed": self.statistics["total_processed"],
            "total_entries_output": len(self.json_output),
            "entries_skipped": self.statistics["skipped"],
            "skip_reasons": self.statistics["skip_reasons"],
            "entries_by_sheet": self.statistics["entries_by_sheet"],
            "tag_statistics": {
                "total_tags": len(self.all_tags),
                "unique_tags": len(tag_counter),
                "top_tags": top_tags,
            },
            "field_coverage": {
                "with_priority": with_priority,
                "with_date": with_date,
                "with_tile_number": with_tile_number,
            },
            "validation": {
                "valid_entries": self.statistics["successful"],
                "invalid_entries": self.statistics["errors"],
                "warnings": len(self.statistics["warnings"]),
            },
        }

        return stats

    def convert(self) -> bool:
        """Main conversion method"""
        self.logger.info("=" * 80)
        self.logger.info("Starting Excel to JSON conversion")
        self.logger.info("=" * 80)

        # Validate input file
        if not self.validate_input_file():
            return False

        try:
            # Process Learning Path first to collect metadata
            for sheet_name, sheet_config in self.config.SHEETS_CONFIG.items():
                if sheet_config["type"] == "learning_path":
                    try:
                        self.process_learning_path(sheet_name)
                    except Exception as e:
                        self.logger.error(
                            f"Failed to process sheet '{sheet_name}': {e}"
                        )

            # Process other sheets
            for sheet_name, sheet_config in self.config.SHEETS_CONFIG.items():
                if sheet_config["type"] != "learning_path":
                    try:
                        if sheet_config["type"] == "blogs":
                            self.process_blogs_sheet(sheet_name, sheet_config)
                        else:
                            self.process_content_sheet(sheet_name, sheet_config)
                    except Exception as e:
                        self.logger.error(
                            f"Failed to process sheet '{sheet_name}': {e}"
                        )
                        # Continue with other sheets

            # Convert entries_by_link to json_output list
            self.json_output = list(self.entries_by_link.values())

            # Update statistics
            self.statistics["successful"] = len(self.json_output)

            # Track seen titles for duplicate detection
            for entry in self.json_output:
                title = entry.get("title", "")
                if title in self.seen_titles:
                    self.statistics["warnings"].append(f"Duplicate title: {title}")
                self.seen_titles.add(title)

            self.logger.info("=" * 80)
            self.logger.info(
                f"Conversion complete: {len(self.json_output)} entries generated"
            )
            self.logger.info("=" * 80)

            return True

        except Exception as e:
            self.logger.error(f"Conversion failed: {e}")
            return False

    def save_output(self):
        """Save JSON, validation report, and statistics"""
        output_dir = Path(self.config.OUTPUT_DIR)
        output_dir.mkdir(exist_ok=True)

        # Save JSON output
        output_file = Path(self.config.OUTPUT_FILE)
        with open(output_file, "w", encoding="utf-8") as f:
            json.dump(self.json_output, f, indent=2, ensure_ascii=False)
        self.logger.info(f"JSON output saved to: {output_file}")

        # Generate and save validation report
        validation_report = self.validate_output()
        report_file = Path(self.config.VALIDATION_REPORT)
        with open(report_file, "w", encoding="utf-8") as f:
            f.write("VALIDATION REPORT\n")
            f.write("=" * 80 + "\n\n")
            f.write(f"Total Entries: {validation_report['total_entries']}\n")
            f.write(f"Valid Entries: {validation_report['valid_entries']}\n")
            f.write(f"Invalid Entries: {validation_report['invalid_entries']}\n")
            f.write(f"Warnings: {len(validation_report['warnings'])}\n\n")

            if validation_report["errors"]:
                f.write("ERRORS:\n")
                f.write("-" * 80 + "\n")
                for error in validation_report["errors"]:
                    f.write(f"  - {error}\n")
                f.write("\n")

            if validation_report["warnings"]:
                f.write("WARNINGS:\n")
                f.write("-" * 80 + "\n")
                for warning in validation_report["warnings"]:
                    f.write(f"  - {warning}\n")

        self.logger.info(f"Validation report saved to: {report_file}")

        # Generate and save statistics
        statistics = self.generate_statistics()
        stats_file = Path(self.config.STATISTICS_FILE)
        with open(stats_file, "w", encoding="utf-8") as f:
            json.dump(statistics, f, indent=2, ensure_ascii=False)
        self.logger.info(f"Statistics saved to: {stats_file}")

        # Print summary
        print("\n" + "=" * 80)
        print("CONVERSION SUMMARY")
        print("=" * 80)
        print(f"[+] Total entries generated: {len(self.json_output)}")
        print(f"[i] Total processed: {self.statistics['total_processed']}")
        print(f"[>] Skipped: {self.statistics['skipped']}")
        print(f"[x] Errors: {self.statistics['errors']}")
        print(f"[!] Warnings: {len(self.statistics['warnings'])}")
        print("\nEntries by sheet:")
        for sheet, count in self.statistics["entries_by_sheet"].items():
            print(f"  - {sheet}: {count}")
        print("\nTop 10 tags:")
        tag_counter = Counter(self.all_tags)
        for tag, count in tag_counter.most_common(10):
            print(f"  - {tag}: {count}")
        print("=" * 80)


def main():
    """Main entry point"""
    import argparse

    parser = argparse.ArgumentParser(
        description="Convert Excel content to JSON format for Dev Hub"
    )
    parser.add_argument(
        "--input", default=config.INPUT_FILE, help="Input Excel file path"
    )
    parser.add_argument(
        "--output", default=config.OUTPUT_FILE, help="Output JSON file path"
    )
    parser.add_argument(
        "--validate-only",
        action="store_true",
        help="Only validate existing output without converting",
    )
    parser.add_argument("--verbose", action="store_true", help="Enable verbose logging")
    parser.add_argument(
        "--no-inference", action="store_true", help="Disable tag inference"
    )

    args = parser.parse_args()

    # Modify config based on arguments
    if args.output != config.OUTPUT_FILE:
        config.OUTPUT_FILE = args.output

    if args.no_inference:
        config.TAG_INFERENCE["enabled"] = False

    if args.verbose:
        config.LOGGING["level"] = "DEBUG"

    if args.validate_only:
        # Validate existing output
        try:
            with open(args.output, "r", encoding="utf-8") as f:
                data = json.load(f)

            converter = ExcelToJsonConverter(args.input, config)
            converter.json_output = data
            converter.all_tags = [
                tag for entry in data for tag in entry.get("tags", [])
            ]

            report = converter.validate_output()
            print(json.dumps(report, indent=2))

            if report["invalid_entries"] > 0:
                sys.exit(1)
        except Exception as e:
            print(f"[FAILED] Validation failed: {e}")
            sys.exit(1)
    else:
        # Run conversion
        converter = ExcelToJsonConverter(args.input, config)
        success = converter.convert()

        if success:
            converter.save_output()
            print(f"\n[SUCCESS] Conversion successful!")
            print(f"[FILE] Output: {config.OUTPUT_FILE}")
            print(f"[STATS] Statistics: {config.STATISTICS_FILE}")
            print(f"[REPORT] Validation Report: {config.VALIDATION_REPORT}")
            print(f"[LOG] Log: {config.LOGGING['file']}")
        else:
            print(f"\n[FAILED] Conversion failed. Check logs for details.")
            sys.exit(1)


if __name__ == "__main__":
    main()
