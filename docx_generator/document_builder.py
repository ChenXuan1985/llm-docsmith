import logging
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor

from docx_generator.config import DocxConfig, StyleConfig
from docx_generator.formatter import (
    ClassDoc,
    ContentFormatter,
    ContentType,
    FormattedContent,
    FunctionDoc,
    ModuleDoc,
)
from docx_generator.template_manager import DocumentTemplate, TemplateManager

logger = logging.getLogger(__name__)


class DocumentBuilder:
    def __init__(self, config: DocxConfig | None = None):
        self.config = config or DocxConfig()
        self.formatter = ContentFormatter(
            self.config.style, self.config.code_highlight
        )
        self.template_manager = TemplateManager(self.config)
        self._document: Document | None = None
        self._current_template: DocumentTemplate | None = None

    def create_document(self, template_name: str = "standard") -> Document:
        self._document = Document()
        self._setup_styles()
        self._setup_margins()
        self._current_template = self.template_manager.get_template(template_name)
        self.template_manager.apply_theme_to_document(self._document)
        return self._document

    def _setup_styles(self) -> None:
        if not self._document:
            return
        style = self.config.style
        normal_style = self._document.styles["Normal"]
        normal_font = normal_style.font
        normal_font.name = style.font_family
        normal_font.size = Pt(style.font_size)
        normal_style.paragraph_format.line_spacing = style.line_spacing
        normal_style.paragraph_format.space_after = Pt(style.paragraph_spacing)
        for i in range(1, 5):
            heading_style = self._document.styles[f"Heading {i}"]
            heading_font = heading_style.font
            heading_font.name = style.heading_font
            heading_font.color.rgb = RGBColor.from_string(style.heading_color)
            heading_sizes = {1: 24, 2: 18, 3: 14, 4: 12}
            heading_font.size = Pt(heading_sizes.get(i, 12))
        code_style = self._document.styles.add_style(
            "CodeBlock", WD_STYLE_TYPE.PARAGRAPH
        )
        code_font = code_style.font
        code_font.name = style.code_font
        code_font.size = Pt(style.code_font_size)

    def _setup_margins(self) -> None:
        if not self._document:
            return
        style = self.config.style
        sections = self._document.sections
        for section in sections:
            section.top_margin = Cm(style.margin_top)
            section.bottom_margin = Cm(style.margin_bottom)
            section.left_margin = Cm(style.margin_left)
            section.right_margin = Cm(style.margin_right)

    def add_cover_page(self, title: str | None = None, subtitle: str | None = None) -> None:
        if not self._document or not self.config.cover_page.enabled:
            return
        cover_config = self.config.cover_page
        doc_title = title or cover_config.title
        doc_subtitle = subtitle or cover_config.subtitle
        for _ in range(4):
            self._document.add_paragraph()
        title_para = self._document.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title_para.add_run(doc_title)
        title_run.font.size = Pt(36)
        title_run.font.bold = True
        title_run.font.color.rgb = RGBColor.from_string(self.config.style.title_color)
        if doc_subtitle:
            self._document.add_paragraph()
            subtitle_para = self._document.add_paragraph()
            subtitle_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            subtitle_run = subtitle_para.add_run(doc_subtitle)
            subtitle_run.font.size = Pt(18)
            subtitle_run.font.color.rgb = RGBColor.from_string(
                self.config.style.heading_color
            )
        for _ in range(6):
            self._document.add_paragraph()
        if cover_config.include_date:
            date_para = self._document.add_paragraph()
            date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            date_run = date_para.add_run(
                f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
            )
            date_run.font.size = Pt(12)
        if cover_config.include_version:
            version_para = self._document.add_paragraph()
            version_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            version_run = version_para.add_run(f"Version: {cover_config.version}")
            version_run.font.size = Pt(12)
        if cover_config.organization:
            org_para = self._document.add_paragraph()
            org_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            org_run = org_para.add_run(cover_config.organization)
            org_run.font.size = Pt(14)
        self._document.add_page_break()

    def add_table_of_contents(self) -> None:
        if not self._document or not self.config.table_of_contents.enabled:
            return
        self._document.add_heading("Table of Contents", level=1)
        paragraph = self._document.add_paragraph()
        run = paragraph.add_run()
        fldChar1 = OxmlElement("w:fldChar")
        fldChar1.set(qn("w:fldCharType"), "begin")
        instrText = OxmlElement("w:instrText")
        instrText.set(qn("xml:space"), "preserve")
        instrText.text = f'TOC \\o "1-{self.config.table_of_contents.max_level}" \\h \\z \\u'
        fldChar2 = OxmlElement("w:fldChar")
        fldChar2.set(qn("w:fldCharType"), "separate")
        fldChar3 = OxmlElement("w:fldChar")
        fldChar3.set(qn("w:fldCharType"), "end")
        run._r.append(fldChar1)
        run._r.append(instrText)
        run._r.append(fldChar2)
        run._r.append(fldChar3)
        self._document.add_page_break()

    def add_heading(self, text: str, level: int = 1) -> None:
        if not self._document:
            return
        self._document.add_heading(text, level=level)

    def add_paragraph(self, text: str) -> None:
        if not self._document:
            return
        self._document.add_paragraph(text)

    def add_code_block(self, code: str, language: str = "python") -> None:
        if not self._document:
            return
        para = self._document.add_paragraph()
        para.style = self._document.styles["CodeBlock"]
        if self.config.code_highlight.enabled and language == "python":
            highlighted = self.formatter.highlight_python_code(code)
            for text, color in highlighted:
                run = para.add_run(text)
                run.font.name = self.config.style.code_font
                run.font.size = Pt(self.config.style.code_font_size)
                if color:
                    run.font.color.rgb = color
        else:
            run = para.add_run(code)
            run.font.name = self.config.style.code_font
            run.font.size = Pt(self.config.style.code_font_size)

    def add_list(self, items: list[str], ordered: bool = False) -> None:
        if not self._document:
            return
        for i, item in enumerate(items):
            if ordered:
                para = self._document.add_paragraph(f"{i + 1}. {item}")
            else:
                para = self._document.add_paragraph(item, style="List Bullet")

    def add_table(self, rows: list[list[str]]) -> None:
        if not self._document or not rows:
            return
        table = self._document.add_table(rows=len(rows), cols=len(rows[0]))
        table.style = "Table Grid"
        for i, row_data in enumerate(rows):
            row = table.rows[i]
            for j, cell_text in enumerate(row_data):
                cell = row.cells[j]
                cell.text = cell_text
                if i == 0:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.font.bold = True

    def add_formatted_content(self, content: FormattedContent) -> None:
        if not self._document:
            return
        match content.content_type:
            case ContentType.HEADING:
                self.add_heading(content.text, content.level)
            case ContentType.TEXT:
                self.add_paragraph(content.text)
            case ContentType.CODE:
                self.add_code_block(content.text, content.language)
            case ContentType.LIST:
                self.add_list(content.items)
            case ContentType.TABLE:
                self.add_table(content.rows)

    def add_function_documentation(self, func_doc: FunctionDoc) -> None:
        contents = self.formatter.format_function_doc(func_doc)
        for content in contents:
            self.add_formatted_content(content)

    def add_class_documentation(self, class_doc: ClassDoc) -> None:
        contents = self.formatter.format_class_doc(class_doc)
        for content in contents:
            self.add_formatted_content(content)

    def add_module_documentation(self, module_doc: ModuleDoc) -> None:
        contents = self.formatter.format_module_doc(module_doc)
        for content in contents:
            self.add_formatted_content(content)

    def build_from_module_docs(self, module_docs: list[ModuleDoc], title: str | None = None) -> Document:
        doc = self.create_document()
        self.add_cover_page(title=title)
        self.add_table_of_contents()
        for module_doc in module_docs:
            self.add_module_documentation(module_doc)
        return doc

    def save(self, output_path: Path, create_backup: bool | None = None) -> Path:
        if not self._document:
            raise RuntimeError("No document to save. Create a document first.")
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        should_backup = (
            create_backup if create_backup is not None else self.config.output.create_backup
        )
        if output_path.exists() and should_backup:
            backup_path = output_path.with_suffix(f".backup.{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx")
            shutil.copy2(output_path, backup_path)
            logger.info(f"Backup created: {backup_path}")
        self._document.save(str(output_path))
        logger.info(f"Document saved: {output_path}")
        return output_path

    def get_output_path(self, module_name: str) -> Path:
        output_dir = self.config.output.output_dir
        filename = self.config.output.filename_template.format(module_name=module_name)
        if self.config.output.include_timestamp:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            stem = Path(filename).stem
            ext = Path(filename).suffix
            filename = f"{stem}_{timestamp}{ext}"
        return output_dir / filename


class BatchDocumentBuilder:
    def __init__(self, config: DocxConfig | None = None):
        self.config = config or DocxConfig()
        self._builders: dict[str, DocumentBuilder] = {}

    def create_builder(self, name: str) -> DocumentBuilder:
        builder = DocumentBuilder(self.config)
        self._builders[name] = builder
        return builder

    def get_builder(self, name: str) -> DocumentBuilder | None:
        return self._builders.get(name)

    def save_all(self) -> dict[str, Path]:
        results = {}
        for name, builder in self._builders.items():
            if builder._document:
                output_path = builder.get_output_path(name)
                builder.save(output_path)
                results[name] = output_path
        return results
