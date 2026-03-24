"""
文档构建器核心模块，负责生成完整的Word文档。

该模块提供以下功能：
- 封面页生成
- 目录生成
- 章节内容组织
- 批量文档生成
- 增量更新支持

使用示例：
    >>> from docx_generator.document_builder import DocumentBuilder
    >>> builder = DocumentBuilder()
    >>> builder.generate_document('source.py', 'output.docx')
"""

import os
import re
import datetime
import hashlib
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple, Union, Set
from dataclasses import dataclass

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.section import Section

from docsmith import (
    Documentation,
    Docstring,
    read_source,
    extract_signatures,
    get_context,
)

from docx_generator.config import (
    DocxConfig,
    StyleConfig,
    load_config,
    DEFAULT_CONFIG,
)
from docx_generator.formatter import ContentFormatter
from docx_generator.template_manager import TemplateManager

@dataclass
class Chapter:
    """章节数据类"""
    title: str
    content: str
    level: int = 1
    code_blocks: Optional[List[Tuple[str, str]]] = None  # (code, language)
    docstrings: Optional[List[Docstring]] = None

@dataclass
class ModuleInfo:
    """模块信息数据类"""
    name: str
    path: str
    docstrings: Documentation
    source_code: str
    last_modified: float
    content_hash: str

class DocumentBuilder:
    """
    文档构建器，负责将Python代码文档转换为格式化的Word文档。

    该类是Word文档生成功能的核心入口，整合了模板、样式和内容格式化功能。

    属性:
        config: DocxConfig实例，文档生成配置
        template_manager: TemplateManager实例，模板管理器
        content_formatter: ContentFormatter实例，内容格式化器
        logger: 日志记录器
    """

    def __init__(
        self,
        config: Optional[DocxConfig] = None,
        template_manager: Optional[TemplateManager] = None,
        config_path: Optional[str] = None,
    ):
        """
        初始化文档构建器。

        参数:
            config: 文档生成配置对象，可选
            template_manager: 模板管理器实例，可选
            config_path: 配置文件路径，可选，若提供则从文件加载配置
        """
        if config_path:
            self.config = load_config(config_path)
        else:
            self.config = config or DEFAULT_CONFIG

        self.template_manager = template_manager or TemplateManager(
            template_config=self.config.template,
            style_config=self.config.style,
        )

        self.content_formatter = ContentFormatter(self.config.style)
        self._setup_logging()
        self._document: Optional[Document] = None

    def _setup_logging(self) -> None:
        """设置日志记录"""
        import logging
        self.logger = logging.getLogger('docx_generator')
        level = getattr(logging, self.config.log_level, logging.INFO)
        self.logger.setLevel(level)

        if not self.logger.handlers:
            handler = logging.StreamHandler()
            formatter = logging.Formatter(
                '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
            )
            handler.setFormatter(formatter)
            self.logger.addHandler(handler)

    def _create_document(self) -> Document:
        """
        创建新的Word文档，应用模板和样式。

        返回:
            Document: 新创建的Word文档对象
        """
        # 尝试使用模板
        template_path = self.template_manager.get_template('chapter')
        if template_path:
            self.logger.info(f"使用模板: {template_path}")
            doc = Document(template_path)
        else:
            doc = Document()

        # 应用页面设置
        self._apply_page_settings(doc)

        return doc

    def _apply_page_settings(self, doc: Document) -> None:
        """
        应用页面设置（边距等）。

        参数:
            doc: Word文档对象
        """
        margin = self.config.style.margin
        for section in doc.sections:
            section.top_margin = Inches(margin['top'])
            section.bottom_margin = Inches(margin['bottom'])
            section.left_margin = Inches(margin['left'])
            section.right_margin = Inches(margin['right'])

    def generate_cover_page(
        self,
        doc: Document,
        title: str,
        subtitle: Optional[str] = None,
        author: str = "llm-docsmith",
        version: str = "1.0",
    ) -> None:
        """
        生成封面页。

        参数:
            doc: Word文档对象
            title: 文档主标题
            subtitle: 文档副标题，可选
            author: 作者名称，默认为"llm-docsmith"
            version: 版本号，默认为"1.0"
        """
        if not self.config.generate_cover:
            self.logger.info("跳过封面页生成（配置禁用）")
            return

        self.logger.info("生成封面页")

        # 添加空段落以实现垂直居中
        for _ in range(5):
            doc.add_paragraph()

        # 主标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(title)
        run.bold = True
        run.font.name = self.config.style.heading_font
        run.font.size = Pt(28)
        run.font.color.rgb = RGBColor.from_string(self.config.style.primary_color.lstrip('#'))

        # 副标题
        if subtitle:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(subtitle)
            run.font.name = self.config.style.font_family
            run.font.size = Pt(16)
            run.font.color.rgb = RGBColor.from_string(self.config.style.secondary_color.lstrip('#'))

        # 添加空段落
        for _ in range(8):
            doc.add_paragraph()

        # 作者和版本信息
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f"作者: {author}")
        run.font.name = self.config.style.font_family
        run.font.size = Pt(12)

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f"版本: {version}")
        run.font.name = self.config.style.font_family
        run.font.size = Pt(12)

        # 日期
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        current_date = datetime.datetime.now().strftime("%Y年%m月%d日")
        run = p.add_run(f"生成日期: {current_date}")
        run.font.name = self.config.style.font_family
        run.font.size = Pt(12)

        # 添加分页符
        doc.add_page_break()

    def generate_table_of_contents(
        self,
        doc: Document,
        title: str = "目录",
    ) -> None:
        """
        生成目录。

        注意：由于Word自动化限制，此方法生成的是静态目录结构。
        在Word中打开文档时需要按F9更新域以获取正确的页码。

        参数:
            doc: Word文档对象
            title: 目录标题，默认为"目录"
        """
        if not self.config.generate_toc:
            self.logger.info("跳过目录生成（配置禁用）")
            return

        self.logger.info("生成目录")

        # 目录标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(title)
        run.bold = True
        run.font.name = self.config.style.heading_font
        run.font.size = Pt(self.config.style.heading_size)

        doc.add_paragraph()

        # 添加TOC域
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # 插入TOC域代码（需要在Word中按F9更新）
        run = p.add_run()
        from docx.oxml import OxmlElement
        from docx.oxml.shared import qn

        fldChar = OxmlElement('w:fldChar')
        fldChar.set(qn('w:fldCharType'), 'begin')
        run._r.append(fldChar)

        instrText = OxmlElement('w:instrText')
        instrText.text = 'TOC \\o "1-3" \\h \\z \\u'
        run._r.append(instrText)

        fldChar = OxmlElement('w:fldChar')
        fldChar.set(qn('w:fldCharType'), 'end')
        run._r.append(fldChar)

        # 提示信息
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run("（注：在Word中按 F9 可更新目录页码）")
        run.font.size = Pt(9)
        run.font.italic = True

        doc.add_page_break()

    def _format_docstring_content(
        self,
        doc: Document,
        docstring: Docstring,
        include_source: bool = False,
        source_code: Optional[str] = None,
    ) -> None:
        """
        格式化并添加文档字符串内容到文档。

        参数:
            doc: Word文档对象
            docstring: Docstring对象，包含文档信息
            include_source: 是否包含源代码块，默认为False
            source_code: 源代码字符串，可选
        """
        # 实体名称（函数或类名）
        heading_level = 3
        p = doc.add_heading(
            f"{docstring.name} ({docstring.node_type})",
            level=heading_level
        )

        # 文档字符串描述
        if docstring.docstring and docstring.docstring != "<SLOT>":
            self.content_formatter.add_paragraph(doc, docstring.docstring)

        # 参数列表
        if docstring.args:
            p = doc.add_paragraph()
            run = p.add_run("参数:")
            run.bold = True

            param_data = []
            for arg in docstring.args:
                param_data.append([
                    arg.name,
                    arg.annotation or "",
                    arg.description or "",
                    arg.default or ""
                ])

            self.content_formatter.create_table(
                doc,
                param_data,
                headers=["名称", "类型", "说明", "默认值"],
                caption=None
            )

        # 返回值
        if docstring.ret and (docstring.ret.description or docstring.ret.annotation):
            p = doc.add_paragraph()
            run = p.add_run("返回值:")
            run.bold = True

            ret_desc = docstring.ret.description or ""
            if docstring.ret.annotation:
                ret_desc = f"({docstring.ret.annotation}) {ret_desc}"

            self.content_formatter.add_paragraph(doc, ret_desc)

        # 源代码
        if include_source and source_code:
            p = doc.add_paragraph()
            run = p.add_run("源代码:")
            run.bold = True

            self.content_formatter.add_code_block(
                doc,
                source_code,
                language='python',
                caption=None
            )

        doc.add_paragraph()  # 添加空行分隔

    def generate_module_documentation(
        self,
        doc: Document,
        module_path: str,
        module_name: Optional[str] = None,
    ) -> None:
        """
        为单个Python模块生成文档。

        参数:
            doc: Word文档对象
            module_path: Python模块文件路径
            module_name: 模块名称，可选，默认为文件名
        """
        self.logger.info(f"生成模块文档: {module_path}")

        if module_name is None:
            module_name = Path(module_path).stem

        # 读取源代码
        source_code = read_source(module_path)
        import libcst as cst
        module = cst.parse_module(source_code)

        # 提取签名（文档信息）
        doc_info = extract_signatures(module, module)

        # 模块标题
        doc.add_heading(f"模块: {module_name}", level=1)

        # 添加模块级别的信息
        self.content_formatter.add_paragraph(
            doc,
            f"文件路径: {module_path}",
            italic=True
        )

        # 统计信息
        func_count = sum(1 for e in doc_info.entries if e.node_type == 'function')
        class_count = sum(1 for e in doc_info.entries if e.node_type == 'class')

        self.content_formatter.add_paragraph(
            doc,
            f"包含 {func_count} 个函数和 {class_count} 个类的文档"
        )

        doc.add_paragraph()

        # 分离函数和类
        functions = [e for e in doc_info.entries if e.node_type == 'function']
        classes = [e for e in doc_info.entries if e.node_type == 'class']

        # 函数部分
        if functions:
            doc.add_heading("函数", level=2)
            for func_doc in functions:
                self._format_docstring_content(
                    doc,
                    func_doc,
                    include_source=self.config.include_source_code,
                    source_code=source_code if self.config.include_source_code else None
                )

        # 类部分
        if classes:
            doc.add_heading("类", level=2)
            for class_doc in classes:
                self._format_docstring_content(
                    doc,
                    class_doc,
                    include_source=False
                )

    def generate_document(
        self,
        source_path: str,
        output_path: Optional[str] = None,
        document_title: Optional[str] = None,
        document_subtitle: Optional[str] = None,
        author: str = "llm-docsmith",
        version: str = "1.0",
    ) -> str:
        """
        为单个Python文件生成完整的Word文档。

        参数:
            source_path: Python源文件路径
            output_path: 输出Word文档路径，可选，默认为配置的输出目录
            document_title: 文档标题，可选，默认为模块名
            document_subtitle: 文档副标题，可选
            author: 作者名称，默认为"llm-docsmith"
            version: 版本号，默认为"1.0"

        返回:
            str: 生成的文档文件路径

        异常:
            FileNotFoundError: 如果源文件不存在
            ValueError: 如果源文件不是Python文件
        """
        source_path = Path(source_path)
        if not source_path.exists():
            raise FileNotFoundError(f"源文件不存在: {source_path}")

        if source_path.suffix.lower() != '.py':
            raise ValueError(f"源文件必须是Python文件: {source_path}")

        # 确定输出路径
        if output_path is None:
            output_dir = Path(self.config.output.output_dir)
            output_dir.mkdir(parents=True, exist_ok=True)
            file_name = self._generate_file_name(source_path.stem)
            output_path = output_dir / f"{file_name}.docx"
        else:
            output_path = Path(output_path)
            output_path.parent.mkdir(parents=True, exist_ok=True)

        self.logger.info(f"生成文档: {source_path} -> {output_path}")

        # 创建文档
        doc = self._create_document()

        # 确定标题
        if document_title is None:
            document_title = f"{source_path.stem} 模块文档"

        # 生成封面
        self.generate_cover_page(
            doc,
            title=document_title,
            subtitle=document_subtitle,
            author=author,
            version=version,
        )

        # 生成目录
        self.generate_table_of_contents(doc)

        # 生成模块文档
        self.generate_module_documentation(doc, str(source_path))

        # 保存文档
        doc.save(str(output_path))
        self.logger.info(f"文档已保存: {output_path}")

        return str(output_path)

    def _generate_file_name(self, base_name: str) -> str:
        """
        根据配置生成输出文件名。

        参数:
            base_name: 基础名称（通常是模块名）

        返回:
            str: 生成的文件名（不含扩展名）
        """
        file_name = self.config.output.file_name_pattern.format(
            name=base_name,
            date=datetime.datetime.now().strftime(self.config.output.date_format),
        )

        if self.config.output.include_timestamp:
            timestamp = datetime.datetime.now().strftime("%H%M%S")
            file_name = f"{file_name}_{timestamp}"

        return file_name

    def _compute_file_hash(self, file_path: Path) -> str:
        """
        计算文件内容的哈希值，用于检测更改。

        参数:
            file_path: 文件路径

        返回:
            str: 文件内容的SHA256哈希值
        """
        with open(file_path, 'rb') as f:
            content = f.read()
            return hashlib.sha256(content).hexdigest()

    def generate_batch_documents(
        self,
        source_paths: List[str],
        output_dir: Optional[str] = None,
        combined_document: bool = False,
        combined_title: str = "项目文档",
    ) -> List[str]:
        """
        批量为多个Python文件生成文档。

        参数:
            source_paths: Python源文件路径列表
            output_dir: 输出目录，可选
            combined_document: 是否合并为单个文档，默认为False
            combined_title: 合并文档的标题，默认为"项目文档"

        返回:
            List[str]: 生成的文档文件路径列表
        """
        if output_dir is None:
            output_dir = Path(self.config.output.output_dir)
        else:
            output_dir = Path(output_dir)

        output_dir.mkdir(parents=True, exist_ok=True)
        generated_files = []

        if combined_document:
            # 生成合并文档
            doc = self._create_document()

            self.generate_cover_page(doc, title=combined_title)
            self.generate_table_of_contents(doc)

            for source_path in source_paths:
                path = Path(source_path)
                if path.suffix.lower() != '.py':
                    self.logger.warning(f"跳过非Python文件: {source_path}")
                    continue

                self.generate_module_documentation(doc, str(path))
                doc.add_page_break()

            output_path = output_dir / f"{self._generate_file_name('combined')}.docx"
            doc.save(str(output_path))
            generated_files.append(str(output_path))

        else:
            # 生成单独文档
            for source_path in source_paths:
                path = Path(source_path)
                if path.suffix.lower() != '.py':
                    self.logger.warning(f"跳过非Python文件: {source_path}")
                    continue

                try:
                    output_file = output_dir / f"{self._generate_file_name(path.stem)}.docx"
                    generated = self.generate_document(
                        source_path=str(path),
                        output_path=str(output_file)
                    )
                    generated_files.append(generated)
                except Exception as e:
                    self.logger.error(f"处理 {source_path} 时出错: {e}")

        return generated_files

    def generate_incremental_document(
        self,
        source_paths: List[str],
        output_path: str,
        cache_file: Optional[str] = None,
        force_update: bool = False,
    ) -> str:
        """
        生成增量更新的文档，只更新已修改的文件。

        参数:
            source_paths: Python源文件路径列表
            output_path: 输出文档路径
            cache_file: 缓存文件路径，可选，用于存储文件状态
            force_update: 强制更新所有文件，忽略更改检测

        返回:
            str: 生成的文档文件路径
        """
        import json

        if cache_file is None:
            cache_file = Path(self.config.output.output_dir) / '.docsmith_cache.json'
        else:
            cache_file = Path(cache_file)

        # 加载缓存
        cache: Dict[str, Dict[str, Any]] = {}
        if cache_file.exists():
            try:
                with open(cache_file, 'r', encoding='utf-8') as f:
                    cache = json.load(f)
            except json.JSONDecodeError:
                self.logger.warning("缓存文件损坏，将重建")

        # 检测更改的文件
        changed_files = []
        for source_path in source_paths:
            path = Path(source_path)
            if path.suffix.lower() != '.py':
                continue

            file_hash = self._compute_file_hash(path)
            file_key = str(path.resolve())

            if force_update or file_key not in cache or cache[file_key]['hash'] != file_hash:
                changed_files.append(str(path))
                cache[file_key] = {
                    'hash': file_hash,
                    'last_processed': datetime.datetime.now().isoformat(),
                }

        if not changed_files:
            self.logger.info("没有文件需要更新")
            return output_path

        self.logger.info(f"检测到 {len(changed_files)} 个文件需要更新")

        # 生成包含所有文件的完整文档
        doc = self._create_document()

        self.generate_cover_page(doc, title="项目文档（增量更新）")
        self.generate_table_of_contents(doc)

        for source_path in source_paths:
            path = Path(source_path)
            if path.suffix.lower() != '.py':
                continue

            is_changed = str(path) in changed_files
            status_marker = "（已更新）" if is_changed else ""

            module_name = path.stem
            if status_marker:
                module_name = f"{module_name} {status_marker}"

            self.generate_module_documentation(doc, str(path))
            doc.add_page_break()

        # 保存文档和缓存
        doc.save(output_path)

        with open(cache_file, 'w', encoding='utf-8') as f:
            json.dump(cache, f, indent=2)

        self.logger.info(f"增量文档已保存: {output_path}")
        return output_path

    def export_to_pdf(
        self,
        docx_path: str,
        pdf_path: Optional[str] = None,
    ) -> str:
        """
        将生成的Word文档导出为PDF格式。

        注意：此功能需要安装 Microsoft Word 或 LibreOffice。
        在Windows上使用Word COM接口，在其他平台上尝试使用LibreOffice。

        参数:
            docx_path: Word文档路径
            pdf_path: 输出PDF路径，可选

        返回:
            str: 生成的PDF文件路径

        异常:
            NotImplementedError: 如果平台不支持PDF导出
            RuntimeError: 如果导出过程中出错
        """
        docx_path = Path(docx_path)
        if not docx_path.exists():
            raise FileNotFoundError(f"Word文档不存在: {docx_path}")

        if pdf_path is None:
            pdf_path = docx_path.with_suffix('.pdf')
        else:
            pdf_path = Path(pdf_path)

        self.logger.info(f"导出PDF: {docx_path} -> {pdf_path}")

        try:
            import platform
            if platform.system() == 'Windows':
                # 使用Windows COM接口
                import win32com.client
                word = win32com.client.DispatchEx("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0

                doc = word.Documents.Open(str(docx_path.resolve()))
                doc.SaveAs(str(pdf_path.resolve()), FileFormat=17)  # wdFormatPDF = 17
                doc.Close()
                word.Quit()
            else:
                # 尝试使用LibreOffice
                import subprocess
                result = subprocess.run([
                    'libreoffice',
                    '--headless',
                    '--convert-to', 'pdf',
                    '--outdir', str(pdf_path.parent),
                    str(docx_path)
                ], capture_output=True, text=True)

                if result.returncode != 0:
                    raise RuntimeError(f"LibreOffice导出失败: {result.stderr}")

        except ImportError as e:
            raise NotImplementedError(
                f"PDF导出需要额外的依赖: {e}\n"
                "在Windows上需要安装pywin32和Microsoft Word\n"
                "在其他平台上需要安装LibreOffice"
            )
        except Exception as e:
            raise RuntimeError(f"PDF导出失败: {e}")

        self.logger.info(f"PDF已保存: {pdf_path}")
        return str(pdf_path)

# 便捷函数
def generate_document(
    source_path: str,
    output_path: Optional[str] = None,
    config_path: Optional[str] = None,
) -> str:
    """
    生成Python文件的Word文档（便捷函数）。

    参数:
        source_path: Python源文件路径
        output_path: 输出路径，可选
        config_path: 配置文件路径，可选

    返回:
        str: 生成的文档路径
    """
    builder = DocumentBuilder(config_path=config_path)
    return builder.generate_document(source_path, output_path)

def generate_batch_documents(
    source_paths: List[str],
    output_dir: Optional[str] = None,
    config_path: Optional[str] = None,
    combined_document: bool = False,
) -> List[str]:
    """
    批量生成Word文档（便捷函数）。

    参数:
        source_paths: Python源文件路径列表
        output_dir: 输出目录，可选
        config_path: 配置文件路径，可选
        combined_document: 是否合并为单个文档

    返回:
        List[str]: 生成的文档路径列表
    """
    builder = DocumentBuilder(config_path=config_path)
    return builder.generate_batch_documents(source_paths, output_dir, combined_document)

def generate_incremental_document(
    source_paths: List[str],
    output_path: str,
    config_path: Optional[str] = None,
    force_update: bool = False,
) -> str:
    """
    生成增量更新的Word文档（便捷函数）。

    参数:
        source_paths: Python源文件路径列表
        output_path: 输出路径
        config_path: 配置文件路径，可选
        force_update: 强制更新所有文件

    返回:
        str: 生成的文档路径
    """
    builder = DocumentBuilder(config_path=config_path)
    return builder.generate_incremental_document(
        source_paths, output_path, force_update=force_update
    )
