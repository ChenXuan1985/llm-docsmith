import json
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, Field, field_validator


class StyleConfig(BaseModel):
    font_family: str = Field(default="Calibri", description="Default font family")
    font_size: int = Field(default=11, ge=8, le=72, description="Default font size in points")
    heading_font: str = Field(default="Calibri Light", description="Font for headings")
    code_font: str = Field(default="Consolas", description="Font for code blocks")
    code_font_size: int = Field(default=9, ge=6, le=24, description="Code font size in points")
    line_spacing: float = Field(default=1.15, ge=1.0, le=3.0, description="Line spacing multiplier")
    paragraph_spacing: int = Field(default=12, ge=0, le=48, description="Paragraph spacing in points")
    margin_top: float = Field(default=2.54, description="Top margin in cm")
    margin_bottom: float = Field(default=2.54, description="Bottom margin in cm")
    margin_left: float = Field(default=2.54, description="Left margin in cm")
    margin_right: float = Field(default=2.54, description="Right margin in cm")
    title_color: str = Field(default="1F4E79", description="Title color in hex")
    heading_color: str = Field(default="2E75B6", description="Heading color in hex")
    code_background: str = Field(default="F5F5F5", description="Code block background color in hex")

    @field_validator("title_color", "heading_color", "code_background")
    @classmethod
    def validate_hex_color(cls, v: str) -> str:
        if not all(c in "0123456789ABCDEFabcdef" for c in v):
            raise ValueError(f"Invalid hex color: {v}")
        return v.upper()


class OutputConfig(BaseModel):
    output_dir: Path = Field(default=Path("./docs"), description="Output directory for generated documents")
    filename_template: str = Field(
        default="{module_name}_documentation.docx",
        description="Template for output filename",
    )
    overwrite: bool = Field(default=False, description="Overwrite existing files without confirmation")
    create_backup: bool = Field(default=True, description="Create backup of existing files")
    auto_save: bool = Field(default=True, description="Automatically save documents")
    include_timestamp: bool = Field(default=False, description="Include timestamp in filename")

    @field_validator("output_dir")
    @classmethod
    def validate_output_dir(cls, v: Path) -> Path:
        return v.resolve()


class CoverPageConfig(BaseModel):
    enabled: bool = Field(default=True, description="Generate cover page")
    title: str = Field(default="Python Documentation", description="Document title")
    subtitle: str = Field(default="", description="Document subtitle")
    include_date: bool = Field(default=True, description="Include generation date")
    include_version: bool = Field(default=False, description="Include version info")
    version: str = Field(default="1.0.0", description="Document version")
    organization: str = Field(default="", description="Organization name")


class TableOfContentsConfig(BaseModel):
    enabled: bool = Field(default=True, description="Generate table of contents")
    max_level: int = Field(default=3, ge=1, le=5, description="Maximum heading level to include")


class CodeHighlightConfig(BaseModel):
    enabled: bool = Field(default=True, description="Enable code highlighting")
    style: Literal["default", "monokai", "github", "vs"] = Field(
        default="default", description="Highlighting style"
    )
    show_line_numbers: bool = Field(default=True, description="Show line numbers in code blocks")


class DocxConfig(BaseModel):
    style: StyleConfig = Field(default_factory=StyleConfig, description="Style configuration")
    output: OutputConfig = Field(default_factory=OutputConfig, description="Output configuration")
    cover_page: CoverPageConfig = Field(default_factory=CoverPageConfig, description="Cover page configuration")
    table_of_contents: TableOfContentsConfig = Field(
        default_factory=TableOfContentsConfig, description="TOC configuration"
    )
    code_highlight: CodeHighlightConfig = Field(
        default_factory=CodeHighlightConfig, description="Code highlighting configuration"
    )
    template_path: Path | None = Field(default=None, description="Path to custom template file")
    include_private: bool = Field(default=False, description="Include private members")
    include_dunder: bool = Field(default=False, description="Include dunder methods")

    @field_validator("template_path")
    @classmethod
    def validate_template_path(cls, v: Path | None) -> Path | None:
        if v is not None and not v.exists():
            raise ValueError(f"Template file not found: {v}")
        return v

    @classmethod
    def from_file(cls, path: Path) -> "DocxConfig":
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return cls.model_validate(data)

    def to_file(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.model_dump(mode="json"), f, indent=2, ensure_ascii=False)


DEFAULT_CONFIG = DocxConfig()
