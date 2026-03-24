import json
import logging
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.shared import Pt, RGBColor
from pydantic import BaseModel

from docx_generator.config import (
    CoverPageConfig,
    DocxConfig,
    StyleConfig,
    TableOfContentsConfig,
)

logger = logging.getLogger(__name__)


@dataclass
class TemplateSection:
    name: str
    level: int = 1
    content: list[Any] = field(default_factory=list)
    subsections: list["TemplateSection"] = field(default_factory=list)


@dataclass
class DocumentTemplate:
    name: str
    description: str
    sections: list[TemplateSection] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)


class TemplateTheme(BaseModel):
    name: str
    primary_color: str = "1F4E79"
    secondary_color: str = "2E75B6"
    accent_color: str = "5B9BD5"
    background_color: str = "FFFFFF"
    text_color: str = "000000"


BUILTIN_THEMES: dict[str, TemplateTheme] = {
    "default": TemplateTheme(
        name="default",
        primary_color="1F4E79",
        secondary_color="2E75B6",
        accent_color="5B9BD5",
    ),
    "dark": TemplateTheme(
        name="dark",
        primary_color="4A90D9",
        secondary_color="6BA3E0",
        accent_color="8BB8E8",
        background_color="1E1E1E",
        text_color="D4D4D4",
    ),
    "minimal": TemplateTheme(
        name="minimal",
        primary_color="333333",
        secondary_color="666666",
        accent_color="999999",
    ),
    "professional": TemplateTheme(
        name="professional",
        primary_color="003366",
        secondary_color="0066CC",
        accent_color="3399FF",
    ),
}


class TemplateManager:
    def __init__(self, config: DocxConfig):
        self.config = config
        self._templates: dict[str, DocumentTemplate] = {}
        self._current_theme: TemplateTheme = BUILTIN_THEMES["default"]
        self._load_builtin_templates()

    def _load_builtin_templates(self) -> None:
        self._templates["standard"] = DocumentTemplate(
            name="standard",
            description="Standard documentation template with cover page, TOC, and sections",
            sections=[
                TemplateSection(name="Cover Page", level=0),
                TemplateSection(name="Table of Contents", level=0),
                TemplateSection(name="Overview", level=1),
                TemplateSection(name="Modules", level=1),
                TemplateSection(name="Classes", level=1),
                TemplateSection(name="Functions", level=1),
            ],
        )
        self._templates["minimal"] = DocumentTemplate(
            name="minimal",
            description="Minimal template without cover page",
            sections=[
                TemplateSection(name="Documentation", level=1),
            ],
        )
        self._templates["api"] = DocumentTemplate(
            name="api",
            description="API documentation template",
            sections=[
                TemplateSection(name="Cover Page", level=0),
                TemplateSection(name="Table of Contents", level=0),
                TemplateSection(name="API Reference", level=1),
                TemplateSection(
                    name="Endpoints",
                    level=2,
                    subsections=[
                        TemplateSection(name="GET", level=3),
                        TemplateSection(name="POST", level=3),
                        TemplateSection(name="PUT", level=3),
                        TemplateSection(name="DELETE", level=3),
                    ],
                ),
            ],
        )

    def get_template(self, name: str = "standard") -> DocumentTemplate:
        if name not in self._templates:
            logger.warning(f"Template '{name}' not found, using 'standard'")
            name = "standard"
        return self._templates[name]

    def register_template(self, template: DocumentTemplate) -> None:
        self._templates[template.name] = template
        logger.info(f"Registered template: {template.name}")

    def load_template_from_file(self, path: Path) -> DocumentTemplate:
        if not path.exists():
            raise FileNotFoundError(f"Template file not found: {path}")
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        sections = self._parse_sections(data.get("sections", []))
        template = DocumentTemplate(
            name=data.get("name", path.stem),
            description=data.get("description", ""),
            sections=sections,
            metadata=data.get("metadata", {}),
        )
        self.register_template(template)
        return template

    def _parse_sections(self, sections_data: list[dict]) -> list[TemplateSection]:
        sections = []
        for section_data in sections_data:
            subsections = self._parse_sections(section_data.get("subsections", []))
            section = TemplateSection(
                name=section_data.get("name", "Unnamed"),
                level=section_data.get("level", 1),
                subsections=subsections,
            )
            sections.append(section)
        return sections

    def save_template_to_file(self, template: DocumentTemplate, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        data = {
            "name": template.name,
            "description": template.description,
            "sections": self._serialize_sections(template.sections),
            "metadata": template.metadata,
        }
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        logger.info(f"Template saved to: {path}")

    def _serialize_sections(self, sections: list[TemplateSection]) -> list[dict]:
        return [
            {
                "name": s.name,
                "level": s.level,
                "subsections": self._serialize_sections(s.subsections),
            }
            for s in sections
        ]

    def set_theme(self, theme_name: str) -> None:
        if theme_name not in BUILTIN_THEMES:
            logger.warning(f"Theme '{theme_name}' not found, using 'default'")
            theme_name = "default"
        self._current_theme = BUILTIN_THEMES[theme_name]
        logger.info(f"Theme set to: {theme_name}")

    def get_current_theme(self) -> TemplateTheme:
        return self._current_theme

    def apply_theme_to_document(self, document: Document) -> None:
        theme = self._current_theme
        for style in document.styles:
            if style.type == 1:
                try:
                    font = style.font
                    font.color.rgb = RGBColor.from_string(theme.text_color)
                except Exception:
                    pass

    def create_custom_template(
        self,
        name: str,
        description: str,
        section_names: list[str],
    ) -> DocumentTemplate:
        sections = [
            TemplateSection(name=name, level=1)
            for name in section_names
        ]
        template = DocumentTemplate(
            name=name,
            description=description,
            sections=sections,
        )
        self.register_template(template)
        return template

    def list_templates(self) -> list[str]:
        return list(self._templates.keys())

    def list_themes(self) -> list[str]:
        return list(BUILTIN_THEMES.keys())
