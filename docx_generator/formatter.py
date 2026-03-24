import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor
from pydantic import BaseModel

from docx_generator.config import CodeHighlightConfig, StyleConfig


class ContentType(Enum):
    TEXT = "text"
    CODE = "code"
    HEADING = "heading"
    LIST = "list"
    TABLE = "table"
    PARAMETER = "parameter"
    RETURN = "return"


@dataclass
class FormattedContent:
    content_type: ContentType
    text: str
    level: int = 1
    items: list[str] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    language: str = "python"
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass
class ParameterInfo:
    name: str
    type_annotation: str | None
    default_value: str | None
    description: str


@dataclass
class ReturnInfo:
    type_annotation: str | None
    description: str


@dataclass
class FunctionDoc:
    name: str
    docstring: str
    parameters: list[ParameterInfo] = field(default_factory=list)
    returns: ReturnInfo | None = None
    raises: list[str] = field(default_factory=list)
    examples: list[str] = field(default_factory=list)
    source_code: str | None = None


@dataclass
class ClassDoc:
    name: str
    docstring: str
    attributes: list[ParameterInfo] = field(default_factory=list)
    methods: list[FunctionDoc] = field(default_factory=list)
    base_classes: list[str] = field(default_factory=list)


@dataclass
class ModuleDoc:
    name: str
    docstring: str | None = None
    functions: list[FunctionDoc] = field(default_factory=list)
    classes: list[ClassDoc] = field(default_factory=list)
    imports: list[str] = field(default_factory=list)


class ContentFormatter:
    def __init__(self, style_config: StyleConfig, code_config: CodeHighlightConfig):
        self.style = style_config
        self.code_config = code_config
        self._keyword_colors = {
            "def": "0000FF",
            "class": "0000FF",
            "import": "0000FF",
            "from": "0000FF",
            "return": "0000FF",
            "if": "0000FF",
            "else": "0000FF",
            "elif": "0000FF",
            "for": "0000FF",
            "while": "0000FF",
            "try": "0000FF",
            "except": "0000FF",
            "with": "0000FF",
            "as": "0000FF",
            "in": "0000FF",
            "not": "0000FF",
            "and": "0000FF",
            "or": "0000FF",
            "True": "008000",
            "False": "008000",
            "None": "008000",
            "self": "94558D",
        }
        self._string_color = "A31515"
        self._comment_color = "008000"
        self._number_color = "098658"

    def format_heading(self, text: str, level: int = 1) -> FormattedContent:
        return FormattedContent(
            content_type=ContentType.HEADING,
            text=text,
            level=level,
        )

    def format_paragraph(self, text: str) -> FormattedContent:
        wrapped = self._wrap_text(text)
        return FormattedContent(
            content_type=ContentType.TEXT,
            text=wrapped,
        )

    def format_code_block(
        self, code: str, language: str = "python", show_line_numbers: bool | None = None
    ) -> FormattedContent:
        show_numbers = (
            show_line_numbers
            if show_line_numbers is not None
            else self.code_config.show_line_numbers
        )
        if show_numbers:
            lines = code.strip().split("\n")
            max_digits = len(str(len(lines)))
            numbered_lines = [
                f"{i + 1:>{max_digits}} | {line}" for i, line in enumerate(lines)
            ]
            code = "\n".join(numbered_lines)
        return FormattedContent(
            content_type=ContentType.CODE,
            text=code,
            language=language,
        )

    def format_list(self, items: list[str], ordered: bool = False) -> FormattedContent:
        if ordered:
            formatted_items = [f"{i + 1}. {item}" for i, item in enumerate(items)]
        else:
            formatted_items = [f"• {item}" for item in items]
        return FormattedContent(
            content_type=ContentType.LIST,
            text="\n".join(formatted_items),
            items=formatted_items,
        )

    def format_parameter_table(self, parameters: list[ParameterInfo]) -> FormattedContent:
        rows = [["Parameter", "Type", "Default", "Description"]]
        for param in parameters:
            rows.append([
                param.name,
                param.type_annotation or "-",
                param.default_value or "-",
                param.description or "-",
            ])
        return FormattedContent(
            content_type=ContentType.TABLE,
            text="",
            rows=rows,
        )

    def format_return_info(self, return_info: ReturnInfo) -> FormattedContent:
        rows = [["Return Type", "Description"]]
        rows.append([
            return_info.type_annotation or "-",
            return_info.description or "-",
        ])
        return FormattedContent(
            content_type=ContentType.TABLE,
            text="",
            rows=rows,
        )

    def format_function_doc(self, func_doc: FunctionDoc) -> list[FormattedContent]:
        contents: list[FormattedContent] = []
        contents.append(self.format_heading(f"def {func_doc.name}()", level=3))
        if func_doc.docstring:
            contents.append(self.format_paragraph(func_doc.docstring))
        if func_doc.parameters:
            contents.append(self.format_heading("Parameters", level=4))
            contents.append(self.format_parameter_table(func_doc.parameters))
        if func_doc.returns:
            contents.append(self.format_heading("Returns", level=4))
            contents.append(self.format_return_info(func_doc.returns))
        if func_doc.raises:
            contents.append(self.format_heading("Raises", level=4))
            contents.append(self.format_list(func_doc.raises))
        if func_doc.examples:
            contents.append(self.format_heading("Examples", level=4))
            for example in func_doc.examples:
                contents.append(self.format_code_block(example))
        if func_doc.source_code:
            contents.append(self.format_heading("Source Code", level=4))
            contents.append(self.format_code_block(func_doc.source_code))
        return contents

    def format_class_doc(self, class_doc: ClassDoc) -> list[FormattedContent]:
        contents: list[FormattedContent] = []
        base_info = ""
        if class_doc.base_classes:
            base_info = f"({', '.join(class_doc.base_classes)})"
        contents.append(self.format_heading(f"class {class_doc.name}{base_info}", level=2))
        if class_doc.docstring:
            contents.append(self.format_paragraph(class_doc.docstring))
        if class_doc.attributes:
            contents.append(self.format_heading("Attributes", level=3))
            contents.append(self.format_parameter_table(class_doc.attributes))
        for method in class_doc.methods:
            contents.extend(self.format_function_doc(method))
        return contents

    def format_module_doc(self, module_doc: ModuleDoc) -> list[FormattedContent]:
        contents: list[FormattedContent] = []
        contents.append(self.format_heading(f"Module: {module_doc.name}", level=1))
        if module_doc.docstring:
            contents.append(self.format_paragraph(module_doc.docstring))
        for func in module_doc.functions:
            contents.extend(self.format_function_doc(func))
        for cls in module_doc.classes:
            contents.extend(self.format_class_doc(cls))
        return contents

    def _wrap_text(self, text: str, max_width: int = 88) -> str:
        paragraphs = text.split("\n")
        result = []
        for paragraph in paragraphs:
            if len(paragraph) <= max_width:
                result.append(paragraph)
                continue
            words = paragraph.split()
            lines = []
            current_line = ""
            for word in words:
                if len(current_line) + len(word) + 1 <= max_width:
                    current_line = current_line + " " + word if current_line else word
                else:
                    if current_line:
                        lines.append(current_line)
                    current_line = word
            if current_line:
                lines.append(current_line)
            result.append("\n".join(lines))
        return "\n".join(result)

    def highlight_python_code(self, code: str) -> list[tuple[str, RGBColor | None]]:
        if not self.code_config.enabled:
            return [(code, None)]
        lines = []
        for line in code.split("\n"):
            highlighted = self._highlight_line(line)
            lines.extend(highlighted)
            lines.append(("\n", None))
        return lines[:-1] if lines else []

    def _highlight_line(self, line: str) -> list[tuple[str, RGBColor | None]]:
        tokens: list[tuple[str, RGBColor | None]] = []
        i = 0
        while i < len(line):
            if line[i] == "#":
                tokens.append((line[i:], RGBColor.from_string(self._comment_color)))
                break
            if line[i] in '"\'':
                quote = line[i]
                if line[i : i + 3] in ('"""', "'''"):
                    end = line.find(line[i : i + 3], i + 3)
                    if end == -1:
                        tokens.append((line[i:], RGBColor.from_string(self._string_color)))
                        break
                    tokens.append(
                        (line[i : end + 3], RGBColor.from_string(self._string_color))
                    )
                    i = end + 3
                else:
                    end = line.find(quote, i + 1)
                    if end == -1:
                        tokens.append((line[i:], RGBColor.from_string(self._string_color)))
                        break
                    tokens.append(
                        (line[i : end + 1], RGBColor.from_string(self._string_color))
                    )
                    i = end + 1
                continue
            if line[i].isdigit() or (line[i] == "-" and i + 1 < len(line) and line[i + 1].isdigit()):
                j = i
                if line[i] == "-":
                    j += 1
                while j < len(line) and (line[j].isdigit() or line[j] == "."):
                    j += 1
                tokens.append((line[i:j], RGBColor.from_string(self._number_color)))
                i = j
                continue
            if line[i].isalpha() or line[i] == "_":
                j = i
                while j < len(line) and (line[j].isalnum() or line[j] == "_"):
                    j += 1
                word = line[i:j]
                color = self._keyword_colors.get(word)
                if color:
                    tokens.append((word, RGBColor.from_string(color)))
                else:
                    tokens.append((word, None))
                i = j
                continue
            tokens.append((line[i], None))
            i += 1
        return tokens
