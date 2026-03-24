"""Template management for Word document generation.

This module provides functionality for managing document templates,
including loading custom templates, creating default templates,
and applying styles consistently across documents.
"""

from __future__ import annotations

import logging
from abc import ABC, abstractmethod
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT

from .config import (
    DocxGeneratorConfig,
    FontConfig,
    HeadingStyle,
    ParagraphStyle,
    PageConfig,
)
from .errors import TemplateError, NotInitializedError
from .utils import validate_file_path, ensure_directory

logger = logging.getLogger(__name__)


@dataclass
class CoverPageData:
    """Data for generating a cover page.

    Attributes:
        title: Main title
        subtitle: Optional subtitle
        author: Optional author name
        date: Optional date string
        version: Optional version string
        company: Optional company name
    """

    title: str
    subtitle: str = ""
    author: str = ""
    date: str = ""
    version: str = ""
    company: str = ""


class StyleApplicator(ABC):
    """Abstract base class for style applicators.

    This class defines the interface for applying styles to document elements.
    """

    @abstractmethod
    def apply(self, element: Any) -> None:
        """Apply style to a document element.

        Args:
            element: The document element to style
        """
        pass


class FontApplicator(StyleApplicator):
    """Applies font configuration to document elements."""

    def __init__(self, font_config: FontConfig) -> None:
        """Initialize with font configuration.

        Args:
            font_config: Font configuration to apply
        """
        self.font_config = font_config

    def apply(self, font: Any) -> None:
        """Apply font configuration to a font object.

        Args:
            font: A docx.shared.Font object
        """
        font.name = self.font_config.name
        font.size = Pt(self.font_config.size)
        font.bold = self.font_config.bold
        font.italic = self.font_config.italic
        font.color.rgb = RGBColor.from_string(self.font_config.color)


class ParagraphStyleApplicator(StyleApplicator):
    """Applies paragraph style configuration."""

    def __init__(self, style: ParagraphStyle) -> None:
        """Initialize with paragraph style configuration.

        Args:
            style: Paragraph style configuration
        """
        self.style = style

    def apply(self, paragraph: Any) -> None:
        """Apply paragraph style configuration.

        Args:
            paragraph: A docx.text.paragraph.Paragraph object
        """
        paragraph_format = paragraph.paragraph_format
        paragraph_format.space_before = Pt(self.style.space_before)
        paragraph_format.space_after = Pt(self.style.space_after)
        paragraph_format.line_spacing = self.style.line_spacing

        alignment_map = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
            "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        }
        paragraph_format.alignment = alignment_map.get(
            self.style.alignment, WD_ALIGN_PARAGRAPH.LEFT
        )


class TemplateManager:
    """Manages document templates and styling for Word document generation.

    This class handles loading custom templates, creating default templates,
    and applying consistent styling across all document elements.

    Attributes:
        config: Configuration object containing style settings
        _document: The current Word document instance
        _font_applicators: Cache of font applicators
    """

    def __init__(self, config: DocxGeneratorConfig | None = None) -> None:
        """Initialize the template manager.

        Args:
            config: Configuration object. If None, uses default configuration.
        """
        self.config = config or DocxGeneratorConfig()
        self._document: Document | None = None
        self._font_applicators: dict[str, FontApplicator] = {}

    def create_document(self) -> Document:
        """Create a new Word document with configured template.

        If a custom template path is specified in the configuration,
        it will be loaded. Otherwise, a new blank document is created
        with default styles applied.

        Returns:
            A new Document instance with styles configured

        Raises:
            TemplateError: If template loading fails
        """
        if self.config.template_path and self.config.template_path.exists():
            logger.info(f"Loading template from {self.config.template_path}")
            try:
                self._document = Document(str(self.config.template_path))
            except Exception as e:
                raise TemplateError(
                    f"Failed to load template: {e}",
                    template_path=self.config.template_path,
                ) from e
        else:
            logger.debug("Creating new blank document")
            self._document = Document()

        # Apply page configuration
        self._apply_page_config()

        # Apply styles
        self._apply_styles()

        return self._document

    def _apply_page_config(self) -> None:
        """Apply page configuration to the document."""
        if self._document is None:
            return

        page_config = self.config.page

        for section in self._document.sections:
            # Set page dimensions
            section.page_width = Inches(page_config.width)
            section.page_height = Inches(page_config.height)

            # Set margins
            section.top_margin = Inches(page_config.margin_top)
            section.bottom_margin = Inches(page_config.margin_bottom)
            section.left_margin = Inches(page_config.margin_left)
            section.right_margin = Inches(page_config.margin_right)

            # Set orientation
            if page_config.orientation == "landscape":
                section.orientation = WD_ORIENT.LANDSCAPE
            else:
                section.orientation = WD_ORIENT.PORTRAIT

    def _apply_styles(self) -> None:
        """Apply configured styles to the document."""
        if self._document is None:
            raise NotInitializedError("No document created. Call create_document() first.")

        # Apply heading styles
        for level, style in self.config.heading_styles.items():
            self._apply_heading_style(level, style)

        # Apply body text style
        self._apply_body_style()

        logger.debug("Styles applied to document")

    def _apply_heading_style(self, level: int, style: HeadingStyle) -> None:
        """Apply heading style to the document.

        Args:
            level: Heading level (1-9)
            style: HeadingStyle configuration
        """
        if self._document is None:
            return

        style_name = f"Heading {level}"
        try:
            docx_style = self._document.styles[style_name]

            # Apply font
            font_applicator = FontApplicator(style.font)
            font_applicator.apply(docx_style.font)

            # Apply paragraph formatting
            paragraph_applicator = ParagraphStyleApplicator(style.paragraph)
            paragraph_applicator.apply(docx_style)

        except KeyError:
            logger.warning(f"Style '{style_name}' not found in document")

    def _apply_body_style(self) -> None:
        """Apply body text style to the Normal style."""
        if self._document is None:
            return

        try:
            normal_style = self._document.styles["Normal"]

            # Apply font
            font_applicator = FontApplicator(self.config.body_style.font)
            font_applicator.apply(normal_style.font)

            # Apply paragraph formatting
            paragraph_applicator = ParagraphStyleApplicator(self.config.body_style)
            paragraph_applicator.apply(normal_style)

        except KeyError:
            logger.warning("Normal style not found in document")

    def get_font_applicator(self, font_config: FontConfig) -> FontApplicator:
        """Get or create a font applicator for the given configuration.

        Args:
            font_config: Font configuration

        Returns:
            FontApplicator instance
        """
        cache_key = f"{font_config.name}_{font_config.size}_{font_config.color}"
        if cache_key not in self._font_applicators:
            self._font_applicators[cache_key] = FontApplicator(font_config)
        return self._font_applicators[cache_key]

    def apply_font_to_run(self, run: Any, font_config: FontConfig) -> None:
        """Apply font configuration to a text run.

        Args:
            run: A docx.text.run.Run object
            font_config: Font configuration to apply
        """
        applicator = self.get_font_applicator(font_config)
        applicator.apply(run.font)

    def apply_paragraph_style(
        self, paragraph: Any, style: ParagraphStyle
    ) -> None:
        """Apply paragraph style configuration.

        Args:
            paragraph: A docx.text.paragraph.Paragraph object
            style: Paragraph style configuration
        """
        applicator = ParagraphStyleApplicator(style)
        applicator.apply(paragraph)

    def create_cover_page(self, document: Document, data: CoverPageData | None = None) -> None:
        """Create a cover page for the document.

        Args:
            document: The Word document to add the cover page to
            data: Cover page data. If None, uses configuration values.
        """
        if not self.config.include_cover:
            return

        if data is None:
            data = CoverPageData(
                title=self.config.cover_title,
                subtitle=self.config.cover_subtitle,
                author=self.config.cover_author,
                date=datetime.now().strftime(self.config.cover_date_format),
            )

        # Add spacing at top
        for _ in range(3):
            document.add_paragraph()

        # Add title
        title_para = document.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title_para.add_run(data.title)
        title_run.font.size = Pt(28)
        title_run.font.bold = True
        title_run.font.color.rgb = RGBColor.from_string("2E74B5")

        # Add spacing
        document.add_paragraph()

        # Add subtitle if provided
        if data.subtitle:
            subtitle_para = document.add_paragraph()
            subtitle_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            subtitle_run = subtitle_para.add_run(data.subtitle)
            subtitle_run.font.size = Pt(16)
            subtitle_run.font.italic = True
            document.add_paragraph()

        # Add author if provided
        if data.author:
            author_para = document.add_paragraph()
            author_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            author_run = author_para.add_run(f"Author: {data.author}")
            author_run.font.size = Pt(12)
            document.add_paragraph()

        # Add date if provided
        if data.date:
            date_para = document.add_paragraph()
            date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            date_run = date_para.add_run(data.date)
            date_run.font.size = Pt(12)
            document.add_paragraph()

        # Add version if provided
        if data.version:
            version_para = document.add_paragraph()
            version_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            version_run = version_para.add_run(f"Version: {data.version}")
            version_run.font.size = Pt(10)
            document.add_paragraph()

        # Add company if provided
        if data.company:
            company_para = document.add_paragraph()
            company_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            company_run = company_para.add_run(data.company)
            company_run.font.size = Pt(10)
            document.add_paragraph()

        # Add page break
        document.add_page_break()
        logger.debug("Cover page created")

    def create_table_of_contents(self, document: Document) -> None:
        """Create a table of contents page.

        Args:
            document: The Word document to add the TOC to
        """
        if not self.config.include_toc:
            return

        # Add TOC heading
        toc_heading = document.add_heading("Table of Contents", level=1)

        # Add placeholder paragraph for TOC
        # Note: python-docx doesn't support creating dynamic TOC fields directly
        # This adds a placeholder that can be updated in Word
        toc_para = document.add_paragraph(
            "[Table of Contents - Press F9 to update after opening in Word]"
        )
        toc_para.italic = True

        # Add instructions
        instr_para = document.add_paragraph()
        instr_run = instr_para.add_run(
            "Note: To update the table of contents, right-click and select 'Update Field'"
        )
        instr_run.font.size = Pt(9)
        instr_run.italic = True
        instr_run.font.color.rgb = RGBColor.from_string("666666")

        # Add page break
        document.add_page_break()
        logger.debug("Table of contents placeholder created")

    def save_template(self, path: Path, overwrite: bool = False) -> None:
        """Save the current document as a template.

        Args:
            path: Path where to save the template
            overwrite: Whether to overwrite existing file

        Raises:
            FileExistsError: If file exists and overwrite is False
            TemplateError: If saving fails
        """
        if path.exists() and not overwrite:
            raise FileExistsError(f"Template file already exists: {path}")

        if self._document is None:
            self.create_document()

        try:
            ensure_directory(path.parent)
            self._document.save(str(path))
            logger.info(f"Template saved to {path}")
        except Exception as e:
            raise TemplateError(
                f"Failed to save template: {e}",
                template_path=path,
            ) from e


class DefaultTemplateFactory:
    """Factory class for creating default document templates.

    This class provides methods to create pre-configured templates
    for common documentation scenarios.
    """

    @staticmethod
    def create_api_document_template(output_path: Path, title: str = "API Documentation") -> None:
        """Create a template optimized for API documentation.

        Args:
            output_path: Path where to save the template
            title: Title for the cover page
        """
        config = DocxGeneratorConfig(
            cover_title=title,
            include_toc=True,
            include_cover=True,
        )

        manager = TemplateManager(config)
        doc = manager.create_document()

        # Add sample structure
        cover_data = CoverPageData(
            title=title,
            subtitle="Comprehensive API Reference",
        )
        manager.create_cover_page(doc, cover_data)
        manager.create_table_of_contents(doc)

        # Save template
        manager.save_template(output_path, overwrite=True)
        logger.info(f"API documentation template created at {output_path}")

    @staticmethod
    def create_technical_spec_template(output_path: Path, title: str = "Technical Specification") -> None:
        """Create a template optimized for technical specifications.

        Args:
            output_path: Path where to save the template
            title: Title for the cover page
        """
        from .config import ParagraphStyle, FontConfig

        config = DocxGeneratorConfig(
            cover_title=title,
            include_toc=True,
            include_cover=True,
            body_style=ParagraphStyle(
                font=FontConfig(name="Times New Roman", size=12),
                alignment="justify",
                line_spacing=1.5,
            ),
        )

        manager = TemplateManager(config)
        doc = manager.create_document()

        # Add sample structure
        cover_data = CoverPageData(
            title=title,
            subtitle="Technical Design Document",
        )
        manager.create_cover_page(doc, cover_data)
        manager.create_table_of_contents(doc)

        # Save template
        manager.save_template(output_path, overwrite=True)
        logger.info(f"Technical specification template created at {output_path}")

    @staticmethod
    def create_user_guide_template(output_path: Path, title: str = "User Guide") -> None:
        """Create a template optimized for user guides.

        Args:
            output_path: Path where to save the template
            title: Title for the cover page
        """
        config = DocxGeneratorConfig(
            cover_title=title,
            include_toc=True,
            include_cover=True,
            include_index=True,
        )

        manager = TemplateManager(config)
        doc = manager.create_document()

        # Add sample structure
        cover_data = CoverPageData(
            title=title,
            subtitle="Complete User Manual",
        )
        manager.create_cover_page(doc, cover_data)
        manager.create_table_of_contents(doc)

        # Save template
        manager.save_template(output_path, overwrite=True)
        logger.info(f"User guide template created at {output_path}")
