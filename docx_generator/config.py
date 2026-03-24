"""Configuration management for Word document generation.

This module provides configuration classes and utilities for customizing
the behavior of the docx generator, including document templates, styles,
and automation options.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal

from pydantic import BaseModel, Field, field_validator, model_validator

from .errors import ConfigurationError, ValidationError
from .utils import validate_rgb_color, ensure_directory, validate_file_path


class FontConfig(BaseModel):
    """Configuration for document fonts.

    Attributes:
        name: Font family name (e.g., 'Arial', 'Times New Roman')
        size: Font size in points
        bold: Whether the font is bold
        italic: Whether the font is italic
        color: Font color in RGB hex format (e.g., '000000' for black)
    """

    name: str = Field(default="Arial", min_length=1, max_length=100)
    size: int = Field(default=11, ge=1, le=200)
    bold: bool = False
    italic: bool = False
    color: str = Field(default="000000", pattern=r"^[0-9A-Fa-f]{6}$")

    @field_validator("color")
    @classmethod
    def validate_color(cls, v: str) -> str:
        """Validate RGB color format."""
        try:
            return validate_rgb_color(v)
        except ValidationError as e:
            raise ValueError(str(e)) from e

    def copy(self, **kwargs: Any) -> "FontConfig":
        """Create a copy with optional modifications."""
        data = self.model_dump()
        data.update(kwargs)
        return FontConfig(**data)


class ParagraphStyle(BaseModel):
    """Configuration for paragraph styling.

    Attributes:
        font: Font configuration for the paragraph
        alignment: Text alignment ('left', 'center', 'right', 'justify')
        space_before: Space before paragraph in points
        space_after: Space after paragraph in points
        line_spacing: Line spacing multiplier (1.0 = single, 1.5 = 1.5 lines, 2.0 = double)
    """

    font: FontConfig = Field(default_factory=FontConfig)
    alignment: Literal["left", "center", "right", "justify"] = "left"
    space_before: float = Field(default=0.0, ge=0)
    space_after: float = Field(default=0.0, ge=0)
    line_spacing: float = Field(default=1.15, ge=0.5, le=5.0)

    def copy(self, **kwargs: Any) -> "ParagraphStyle":
        """Create a copy with optional modifications."""
        data = self.model_dump()
        data.update(kwargs)
        return ParagraphStyle(**data)


class HeadingStyle(BaseModel):
    """Configuration for heading styles.

    Attributes:
        level: Heading level (1-9)
        font: Font configuration
        paragraph: Paragraph styling
        numbering: Whether to include numbering
    """

    level: int = Field(ge=1, le=9, default=1)
    font: FontConfig = Field(default_factory=lambda: FontConfig(size=16, bold=True))
    paragraph: ParagraphStyle = Field(
        default_factory=lambda: ParagraphStyle(
            alignment="left", space_before=12.0, space_after=6.0
        )
    )
    numbering: bool = True

    @model_validator(mode="after")
    def validate_level_consistency(self) -> "HeadingStyle":
        """Ensure level matches the style configuration."""
        # Font size should decrease with increasing level
        expected_sizes = {1: 20, 2: 16, 3: 14, 4: 12, 5: 11}
        if self.level in expected_sizes and self.font.size > expected_sizes[self.level] + 4:
            # Auto-adjust font size if it's too large for the level
            self.font.size = expected_sizes.get(self.level, 11)
        return self


class CodeStyle(BaseModel):
    """Configuration for code block styling.

    Attributes:
        font: Font configuration for code
        background_color: Background color in RGB hex format
        border: Whether to add a border around code blocks
        line_numbers: Whether to show line numbers
        tab_size: Number of spaces per tab
    """

    font: FontConfig = Field(
        default_factory=lambda: FontConfig(name="Consolas", size=10)
    )
    background_color: str = Field(default="F5F5F5", pattern=r"^[0-9A-Fa-f]{6}$")
    border: bool = True
    line_numbers: bool = False
    tab_size: int = Field(default=4, ge=2, le=8)

    @field_validator("background_color")
    @classmethod
    def validate_bg_color(cls, v: str) -> str:
        """Validate RGB color format."""
        try:
            return validate_rgb_color(v)
        except ValidationError as e:
            raise ValueError(str(e)) from e


class TableStyle(BaseModel):
    """Configuration for table styling.

    Attributes:
        header_bg_color: Header row background color
        header_font: Font configuration for header
        cell_font: Font configuration for cells
        border_color: Border color in RGB hex format
        banded_rows: Whether to alternate row colors
        banded_color: Color for banded rows
    """

    header_bg_color: str = Field(default="4472C4", pattern=r"^[0-9A-Fa-f]{6}$")
    header_font: FontConfig = Field(
        default_factory=lambda: FontConfig(bold=True, color="FFFFFF")
    )
    cell_font: FontConfig = Field(default_factory=FontConfig)
    border_color: str = Field(default="D9D9D9", pattern=r"^[0-9A-Fa-f]{6}$")
    banded_rows: bool = True
    banded_color: str = Field(default="F2F2F2", pattern=r"^[0-9A-Fa-f]{6}$")

    @field_validator("header_bg_color", "border_color", "banded_color")
    @classmethod
    def validate_colors(cls, v: str) -> str:
        """Validate RGB color format."""
        try:
            return validate_rgb_color(v)
        except ValidationError as e:
            raise ValueError(str(e)) from e


class PageConfig(BaseModel):
    """Configuration for page layout.

    Attributes:
        width: Page width in inches
        height: Page height in inches
        margin_top: Top margin in inches
        margin_bottom: Bottom margin in inches
        margin_left: Left margin in inches
        margin_right: Right margin in inches
        orientation: Page orientation ('portrait' or 'landscape')
    """

    width: float = Field(default=8.5, ge=4.0, le=20.0)
    height: float = Field(default=11.0, ge=4.0, le=20.0)
    margin_top: float = Field(default=1.0, ge=0.0, le=5.0)
    margin_bottom: float = Field(default=1.0, ge=0.0, le=5.0)
    margin_left: float = Field(default=1.0, ge=0.0, le=5.0)
    margin_right: float = Field(default=1.0, ge=0.0, le=5.0)
    orientation: Literal["portrait", "landscape"] = "portrait"

    @model_validator(mode="after")
    def validate_orientation(self) -> "PageConfig":
        """Ensure dimensions match orientation."""
        if self.orientation == "landscape" and self.width < self.height:
            self.width, self.height = self.height, self.width
        elif self.orientation == "portrait" and self.width > self.height:
            self.width, self.height = self.height, self.width
        return self


class DocxGeneratorConfig(BaseModel):
    """Main configuration class for the docx generator.

    This class encapsulates all configuration options for generating
    Word documents from Python code documentation.

    Attributes:
        template_path: Path to a custom Word template file (.dotx)
        output_dir: Directory where generated documents will be saved
        auto_save: Whether to automatically save documents without prompting
        overwrite_existing: Whether to overwrite existing files without confirmation
        include_toc: Whether to include a table of contents
        include_cover: Whether to include a cover page
        include_index: Whether to include an index at the end
        cover_title: Title to display on the cover page
        cover_subtitle: Subtitle to display on the cover page
        cover_author: Author name for the cover page
        cover_date_format: Date format for the cover page
        heading_styles: Dictionary mapping heading levels to their styles
        body_style: Style for body text paragraphs
        code_style: Style for code blocks
        table_style: Style for tables
        page: Page layout configuration
    """

    template_path: Path | None = None
    output_dir: Path = Field(default_factory=lambda: Path("./output"))
    auto_save: bool = True
    overwrite_existing: bool = False
    include_toc: bool = True
    include_cover: bool = True
    include_index: bool = False
    cover_title: str = Field(default="Python API Documentation", min_length=1)
    cover_subtitle: str = ""
    cover_author: str = ""
    cover_date_format: str = "%Y-%m-%d"
    heading_styles: dict[int, HeadingStyle] = Field(default_factory=dict)
    body_style: ParagraphStyle = Field(default_factory=ParagraphStyle)
    code_style: CodeStyle = Field(default_factory=CodeStyle)
    table_style: TableStyle = Field(default_factory=TableStyle)
    page: PageConfig = Field(default_factory=PageConfig)

    def __init__(self, **data: Any) -> None:
        """Initialize configuration with default heading styles."""
        super().__init__(**data)
        if not self.heading_styles:
            self.heading_styles = self._default_heading_styles()

    def _default_heading_styles(self) -> dict[int, HeadingStyle]:
        """Generate default heading styles for levels 1-4."""
        return {
            1: HeadingStyle(
                level=1,
                font=FontConfig(size=20, bold=True, color="2E74B5"),
                paragraph=ParagraphStyle(
                    alignment="left", space_before=24.0, space_after=12.0
                ),
            ),
            2: HeadingStyle(
                level=2,
                font=FontConfig(size=16, bold=True, color="2E74B5"),
                paragraph=ParagraphStyle(
                    alignment="left", space_before=18.0, space_after=6.0
                ),
            ),
            3: HeadingStyle(
                level=3,
                font=FontConfig(size=14, bold=True, color="1F4E79"),
                paragraph=ParagraphStyle(
                    alignment="left", space_before=12.0, space_after=6.0
                ),
            ),
            4: HeadingStyle(
                level=4,
                font=FontConfig(size=12, bold=True, color="1F4E79"),
                paragraph=ParagraphStyle(
                    alignment="left", space_before=12.0, space_after=6.0
                ),
            ),
        }

    @field_validator("template_path")
    @classmethod
    def validate_template_path(cls, v: Path | None) -> Path | None:
        """Validate that template file exists if provided."""
        if v is not None:
            try:
                validate_file_path(v, must_exist=True, must_be_file=True)
            except Exception as e:
                raise ValueError(f"Invalid template path: {e}") from e
        return v

    @field_validator("output_dir")
    @classmethod
    def validate_output_dir(cls, v: Path) -> Path:
        """Ensure output directory exists or can be created."""
        try:
            return ensure_directory(v, create=True)
        except Exception as e:
            raise ValueError(f"Invalid output directory: {e}") from e

    @field_validator("cover_title")
    @classmethod
    def validate_cover_title(cls, v: str) -> str:
        """Validate cover title is not empty."""
        if not v or not v.strip():
            raise ValueError("Cover title cannot be empty")
        return v.strip()

    def get_heading_style(self, level: int) -> HeadingStyle:
        """Get the heading style for a specific level.

        Args:
            level: Heading level (1-9)

        Returns:
            HeadingStyle configuration for the specified level

        Raises:
            ConfigurationError: If level is invalid
        """
        if not 1 <= level <= 9:
            raise ConfigurationError(
                f"Heading level must be between 1 and 9, got {level}",
                details={"level": level},
            )

        if level in self.heading_styles:
            return self.heading_styles[level]

        # Return a default style for unspecified levels
        return HeadingStyle(level=level)

    def set_heading_style(self, level: int, style: HeadingStyle) -> None:
        """Set a heading style for a specific level.

        Args:
            level: Heading level (1-9)
            style: Heading style configuration
        """
        if not 1 <= level <= 9:
            raise ConfigurationError(
                f"Heading level must be between 1 and 9, got {level}",
                details={"level": level},
            )
        style.level = level
        self.heading_styles[level] = style

    def to_dict(self) -> dict[str, Any]:
        """Convert configuration to dictionary."""
        return self.model_dump()

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "DocxGeneratorConfig":
        """Create configuration from dictionary."""
        return cls(**data)


@dataclass
class GenerationOptions:
    """Options for controlling document generation behavior.

    This dataclass provides runtime options that can be passed
to the document builder to control generation behavior.

    Attributes:
        batch_mode: Whether to process multiple files in batch
        incremental: Whether to only update changed sections
        include_source: Whether to include source code in documentation
        include_private: Whether to include private members (starting with _)
        include_dunder: Whether to include dunder methods (starting and ending with __)
        include_docstrings: Whether to include docstrings in output
        include_type_hints: Whether to include type hints in signatures
        include_imports: Whether to include import statements in documentation
        max_line_length: Maximum line length for code blocks
        exclude_patterns: List of glob patterns to exclude
        include_patterns: List of glob patterns to include (overrides excludes)
    """

    batch_mode: bool = False
    incremental: bool = False
    include_source: bool = False
    include_private: bool = False
    include_dunder: bool = False
    include_docstrings: bool = True
    include_type_hints: bool = True
    include_imports: bool = True
    max_line_length: int = 88
    exclude_patterns: list[str] = field(default_factory=list)
    include_patterns: list[str] = field(default_factory=list)

    def __post_init__(self) -> None:
        """Validate options after initialization."""
        if self.max_line_length < 40:
            raise ConfigurationError(
                "max_line_length must be at least 40",
                details={"max_line_length": self.max_line_length},
            )
        if self.max_line_length > 200:
            raise ConfigurationError(
                "max_line_length must be at most 200",
                details={"max_line_length": self.max_line_length},
            )

    def should_include_file(self, file_path: Path) -> bool:
        """Check if a file should be included based on patterns.

        Args:
            file_path: Path to check

        Returns:
            True if file should be included
        """
        import fnmatch

        name = file_path.name

        # Check include patterns first
        if self.include_patterns:
            return any(fnmatch.fnmatch(name, p) for p in self.include_patterns)

        # Then check exclude patterns
        if self.exclude_patterns:
            return not any(fnmatch.fnmatch(name, p) for p in self.exclude_patterns)

        return True

    def copy(self, **kwargs: Any) -> "GenerationOptions":
        """Create a copy with optional modifications."""
        data = {
            "batch_mode": self.batch_mode,
            "incremental": self.incremental,
            "include_source": self.include_source,
            "include_private": self.include_private,
            "include_dunder": self.include_dunder,
            "include_docstrings": self.include_docstrings,
            "include_type_hints": self.include_type_hints,
            "max_line_length": self.max_line_length,
            "exclude_patterns": self.exclude_patterns.copy(),
            "include_patterns": self.include_patterns.copy(),
        }
        data.update(kwargs)
        return GenerationOptions(**data)
