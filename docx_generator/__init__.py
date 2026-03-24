"""
Word文档生成器模块，用于将Python代码文档转换为格式化的Word文档。

该模块提供以下功能：
- 配置管理：管理文档生成的配置选项
- 内容格式化：处理代码、表格、列表等内容的格式化
- 模板管理：管理文档模板和样式配置
- 文档构建：构建完整的Word文档，包括封面、目录、章节等

使用示例：
    >>> from docx_generator import generate_document
    >>> generate_document('source_file.py', 'output.docx')
"""

from docx_generator.config import (
    DocxConfig,
    StyleConfig,
    OutputConfig,
    TemplateConfig,
    load_config,
    DEFAULT_CONFIG,
)
from docx_generator.document_builder import (
    DocumentBuilder,
    generate_document,
    generate_batch_documents,
    generate_incremental_document,
)
from docx_generator.formatter import (
    ContentFormatter,
    CodeHighlighter,
    TableFormatter,
    ListFormatter,
)
from docx_generator.template_manager import (
    TemplateManager,
    Theme,
    TemplateNotFoundError,
)

__all__ = [
    # 配置相关
    "DocxConfig",
    "StyleConfig",
    "OutputConfig",
    "TemplateConfig",
    "load_config",
    "DEFAULT_CONFIG",
    # 文档构建相关
    "DocumentBuilder",
    "generate_document",
    "generate_batch_documents",
    "generate_incremental_document",
    # 格式化相关
    "ContentFormatter",
    "CodeHighlighter",
    "TableFormatter",
    "ListFormatter",
    # 模板相关
    "TemplateManager",
    "Theme",
    "TemplateNotFoundError",
]

__version__ = "0.1.0"
