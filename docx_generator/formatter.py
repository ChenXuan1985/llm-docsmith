"""Content formatting for Word document generation.

This module provides functionality for formatting various types of content
including code blocks, tables, lists, and styled text for Word documents.
"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass
from typing import Any, Protocol
from abc import ABC, abstractmethod

from docx.document import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from .config import (
    DocxGeneratorConfig,
    FontConfig,
    CodeStyle,
    TableStyle,
    GenerationOptions,
)
from .template_manager import TemplateManager, FontApplicator, ParagraphStyleApplicator
from .errors import FormattingError

logger = logging.getLogger(__name__)


class ContentElement(ABC):
    """Abstract base class for document content elements."""

    @abstractmethod
    def render(self, document: Document, formatter: "ContentFormatter") -> Any:
        """Render this element to the document.

        Args:
            document: The Word document
            formatter: The content formatter

        Returns:
            The rendered element
        """
        pass


@dataclass
class FormattedText:
    """Represents a piece of text with formatting.

    Attributes:
        text: The text content
        font: Font configuration
    """

    text: str
    font: FontConfig | None = None


@dataclass
class CodeBlock(ContentElement):
    """Represents a code block with metadata.

    Attributes:
        code: The source code
        language: Programming language for syntax highlighting
        filename: Optional filename for the code
    """

    code: str
    language: str = "python"
    filename: str | None = None

    def render(self, document: Document, formatter: "ContentFormatter") -> Any:
        """Render the code block to the document."""
        return formatter.add_code_block(document, self)


@dataclass
class ParameterInfo:
    """Represents a function parameter.

    Attributes:
        name: Parameter name
        type_annotation: Type hint if available
        description: Parameter description
        default_value: Default value if any
    """

    name: str
    type_annotation: str | None = None
    description: str = ""
    default_value: str | None = None


@dataclass
class FunctionInfo(ContentElement):
    """Represents a function or method.

    Attributes:
        name: Function name
        signature: Function signature string
        docstring: Function documentation
        parameters: List of parameters
        return_type: Return type annotation
        return_description: Return value description
        is_method: Whether this is a class method
        is_async: Whether this is an async function
    """

    name: str
    signature: str
    docstring: str = ""
    parameters: list[ParameterInfo] | None = None
    return_type: str | None = None
    return_description: str = ""
    is_method: bool = False
    is_async: bool = False

    def render(self, document: Document, formatter: "ContentFormatter") -> None:
        """Render the function documentation to the document."""
        formatter.add_function_documentation(document, self)


@dataclass
class ClassInfo(ContentElement):
    """Represents a class definition.

    Attributes:
        name: Class name
        docstring: Class documentation
        bases: List of base classes
        methods: List of class methods
        attributes: List of class attributes
    """

    name: str
    docstring: str = ""
    bases: list[str] | None = None
    methods: list[FunctionInfo] | None = None
    attributes: list[ParameterInfo] | None = None

    def render(self, document: Document, formatter: "ContentFormatter") -> None:
        """Render the class documentation to the document."""
        formatter.add_class_documentation(document, self)


class ContentFormatter:
    """Formats various types of content for Word documents.

    This class provides methods for formatting code blocks, tables,
    lists, and other content elements with consistent styling.

    Attributes:
        config: Generator configuration
        template_manager: Template manager for styling
        options: Generation options
    """

    def __init__(
        self,
        config: DocxGeneratorConfig | None = None,
        options: GenerationOptions | None = None,
    ) -> None:
        """Initialize the content formatter.

        Args:
            config: Configuration object. If None, uses default.
            options: Generation options. If None, uses default.
        """
        self.config = config or DocxGeneratorConfig()
        self.template_manager = TemplateManager(self.config)
        self.options = options or GenerationOptions()

    def add_heading(
        self, document: Document, text: str, level: int = 1
    ) -> Any:
        """Add a heading to the document.

        Args:
            document: The Word document
            text: Heading text
            level: Heading level (1-9)

        Returns:
            The created paragraph

        Raises:
            FormattingError: If level is invalid
        """
        if not 1 <= level <= 9:
            raise FormattingError(
                f"Heading level must be between 1 and 9, got {level}",
                details={"level": level},
            )

        try:
            heading = document.add_heading(level=level)
            run = heading.add_run(text)

            # Apply custom style if configured
            style = self.config.get_heading_style(level)
            self.template_manager.apply_font_to_run(run, style.font)
            self.template_manager.apply_paragraph_style(heading, style.paragraph)

            return heading
        except Exception as e:
            raise FormattingError(f"Failed to add heading: {e}") from e

    def add_paragraph(
        self,
        document: Document,
        text: str,
        style: str | None = None,
        font: FontConfig | None = None,
    ) -> Any:
        """Add a paragraph to the document.

        Args:
            document: The Word document
            text: Paragraph text
            style: Optional paragraph style name
            font: Optional font configuration

        Returns:
            The created paragraph
        """
        try:
            if style:
                paragraph = document.add_paragraph(style=style)
            else:
                paragraph = document.add_paragraph()

            run = paragraph.add_run(text)

            if font:
                self.template_manager.apply_font_to_run(run, font)
            else:
                self.template_manager.apply_font_to_run(
                    run, self.config.body_style.font
                )

            return paragraph
        except Exception as e:
            raise FormattingError(f"Failed to add paragraph: {e}") from e

    def add_code_block(self, document: Document, code_block: CodeBlock) -> Any:
        """Add a formatted code block to the document.

        Args:
            document: The Word document
            code_block: Code block to format

        Returns:
            The created paragraph or table containing the code
        """
        code_style = self.config.code_style

        try:
            # Add filename if provided
            if code_block.filename:
                filename_para = document.add_paragraph()
                filename_run = filename_para.add_run(f"File: {code_block.filename}")
                filename_run.italic = True
                filename_run.font.size = Pt(9)

            # Create a table for the code block (for background and border)
            if code_style.border:
                table = document.add_table(rows=1, cols=1)
                table.style = "Table Grid"

                # Set table width to full page width
                table.autofit = False
                table.allow_autofit = False
                table.columns[0].width = Inches(6)

                cell = table.cell(0, 0)

                # Set background color
                if code_style.background_color:
                    shading_elm = OxmlElement("w:shd")
                    shading_elm.set(qn("w:fill"), code_style.background_color)
                    cell._tc.get_or_add_tcPr().append(shading_elm)

                # Clear cell and add code
                cell.text = ""
                paragraph = cell.paragraphs[0]

                # Process code lines
                lines = code_block.code.split("\n")
                for i, line in enumerate(lines):
                    run = paragraph.add_run(line)
                    run.font.name = code_style.font.name
                    run.font.size = Pt(code_style.font.size)

                    if i < len(lines) - 1:
                        run = paragraph.add_run("\n")

                # Add spacing after code block
                document.add_paragraph()

                return table
            else:
                # Simple paragraph-based code block
                paragraph = document.add_paragraph()
                run = paragraph.add_run(code_block.code)
                run.font.name = code_style.font.name
                run.font.size = Pt(code_style.font.size)

                return paragraph
        except Exception as e:
            raise FormattingError(f"Failed to add code block: {e}") from e

    def add_function_documentation(
        self, document: Document, func_info: FunctionInfo
    ) -> None:
        """Add function documentation to the document.

        Args:
            document: The Word document
            func_info: Function information to document
        """
        try:
            # Add function signature as heading
            prefix = "async def " if func_info.is_async else "def "
            signature_text = f"{prefix}{func_info.name}"
            self.add_heading(document, signature_text, level=2)

            # Add docstring
            if func_info.docstring:
                self.add_paragraph(document, func_info.docstring)

            # Add parameters table
            if func_info.parameters:
                self._add_parameters_table(document, func_info.parameters)

            # Add return information
            if func_info.return_type or func_info.return_description:
                self._add_return_info(
                    document,
                    func_info.return_type,
                    func_info.return_description,
                )
        except Exception as e:
            raise FormattingError(
                f"Failed to add function documentation: {e}",
                details={"function": func_info.name},
            ) from e

    def _add_parameters_table(
        self, document: Document, parameters: list[ParameterInfo]
    ) -> None:
        """Add a table documenting function parameters.

        Args:
            document: The Word document
            parameters: List of parameters to document
        """
        if not parameters:
            return

        try:
            # Add "Parameters" heading
            self.add_heading(document, "Parameters", level=3)

            # Create table
            table = document.add_table(rows=1, cols=3)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.LEFT

            # Header row
            header_cells = table.rows[0].cells
            headers = ["Name", "Type", "Description"]
            for i, header in enumerate(headers):
                header_cells[i].text = header
                # Style header
                for paragraph in header_cells[i].paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True

            # Data rows
            for param in parameters:
                row_cells = table.add_row().cells
                row_cells[0].text = param.name
                row_cells[1].text = param.type_annotation or "Any"

                # Build description with default value
                description = param.description or ""
                if param.default_value:
                    description += f" (default: {param.default_value})"
                row_cells[2].text = description

            document.add_paragraph()
        except Exception as e:
            raise FormattingError(f"Failed to add parameters table: {e}") from e

    def _add_return_info(
        self,
        document: Document,
        return_type: str | None,
        return_description: str,
    ) -> None:
        """Add return value information.

        Args:
            document: The Word document
            return_type: Return type annotation
            return_description: Return value description
        """
        try:
            self.add_heading(document, "Returns", level=3)

            return_text = ""
            if return_type:
                return_text += f"**{return_type}**"
            if return_description:
                if return_text:
                    return_text += " - "
                return_text += return_description

            self.add_paragraph(document, return_text)
        except Exception as e:
            raise FormattingError(f"Failed to add return info: {e}") from e

    def add_class_documentation(
        self, document: Document, class_info: ClassInfo
    ) -> None:
        """Add class documentation to the document.

        Args:
            document: The Word document
            class_info: Class information to document
        """
        try:
            # Add class name as heading
            bases_str = ""
            if class_info.bases:
                bases_str = f"({', '.join(class_info.bases)})"
            self.add_heading(document, f"class {class_info.name}{bases_str}", level=2)

            # Add docstring
            if class_info.docstring:
                self.add_paragraph(document, class_info.docstring)

            # Add attributes section
            if class_info.attributes:
                self.add_heading(document, "Attributes", level=3)
                for attr in class_info.attributes:
                    attr_text = f"**{attr.name}**"
                    if attr.type_annotation:
                        attr_text += f" ({attr.type_annotation})"
                    if attr.description:
                        attr_text += f": {attr.description}"
                    self.add_paragraph(document, attr_text)

            # Add methods section
            if class_info.methods:
                self.add_heading(document, "Methods", level=3)
                for method in class_info.methods:
                    self.add_function_documentation(document, method)
        except Exception as e:
            raise FormattingError(
                f"Failed to add class documentation: {e}",
                details={"class": class_info.name},
            ) from e

    def add_bullet_list(
        self, document: Document, items: list[str], level: int = 0
    ) -> None:
        """Add a bullet list to the document.

        Args:
            document: The Word document
            items: List of items
            level: Indentation level
        """
        try:
            for item in items:
                paragraph = document.add_paragraph(item, style="List Bullet")
                paragraph.paragraph_format.left_indent = Inches(0.25 * (level + 1))
        except Exception as e:
            raise FormattingError(f"Failed to add bullet list: {e}") from e

    def add_numbered_list(
        self, document: Document, items: list[str], level: int = 0
    ) -> None:
        """Add a numbered list to the document.

        Args:
            document: The Word document
            items: List of items
            level: Indentation level
        """
        try:
            for item in items:
                paragraph = document.add_paragraph(item, style="List Number")
                paragraph.paragraph_format.left_indent = Inches(0.25 * (level + 1))
        except Exception as e:
            raise FormattingError(f"Failed to add numbered list: {e}") from e

    def format_signature(self, signature: str, max_length: int = 80) -> str:
        """Format a function signature with proper line breaks.

        Args:
            signature: The signature string
            max_length: Maximum line length

        Returns:
            Formatted signature
        """
        if len(signature) <= max_length:
            return signature

        # Try to break at commas
        parts = signature.split(", ")
        if len(parts) > 1:
            lines = [parts[0]]
            current_line = parts[0]

            for part in parts[1:]:
                if len(current_line) + len(part) + 2 <= max_length:
                    current_line += ", " + part
                    lines[-1] = current_line
                else:
                    lines.append("    " + part)
                    current_line = "    " + part

            return ",\n".join(lines)

        return signature

    def highlight_code(self, code: str, language: str = "python") -> list[FormattedText]:
        """Apply syntax highlighting to code.

        Note: This is a basic implementation. For full syntax highlighting,
        consider integrating with Pygments.

        Args:
            code: Source code
            language: Programming language

        Returns:
            List of formatted text segments
        """
        # Basic keyword highlighting for Python
        keywords = {
            "def", "class", "if", "else", "elif", "for", "while",
            "try", "except", "finally", "with", "as", "import",
            "from", "return", "yield", "raise", "pass", "break",
            "continue", "lambda", "and", "or", "not", "in", "is",
            "None", "True", "False",
        }

        result = []
        words = re.split(r"(\s+|[()\[\]{}:;,.])", code)

        keyword_font = FontConfig(color="0000FF", bold=True)
        string_font = FontConfig(color="008000")
        comment_font = FontConfig(color="808080", italic=True)

        for word in words:
            if not word:
                continue

            if word in keywords:
                result.append(FormattedText(word, keyword_font))
            elif word.startswith(("\"", "\"\"\"", "'", "'''")):
                result.append(FormattedText(word, string_font))
            elif word.startswith("#"):
                result.append(FormattedText(word, comment_font))
            else:
                result.append(FormattedText(word))

        return result
