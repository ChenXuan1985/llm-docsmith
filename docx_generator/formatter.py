"""
内容格式化器模块，处理代码高亮、表格、列表等内容的格式化。

该模块提供以下功能：
- 代码高亮：为Python代码添加颜色和样式
- 表格格式化：创建和格式化表格
- 列表格式化：创建有序和无序列表
- 文本格式化：处理富文本格式

使用示例：
    >>> from docx_generator.formatter import ContentFormatter
    >>> formatter = ContentFormatter()
    >>> formatter.highlight_code('print("Hello World")')
    <docx.document.Paragraph object>
"""

import re
from typing import List, Dict, Any, Optional, Tuple, Union
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.table import Table
from docx.text.paragraph import Paragraph

from docx_generator.config import StyleConfig

# Python关键字列表
PYTHON_KEYWORDS = {
    'False', 'None', 'True', 'and', 'as', 'assert', 'async', 'await',
    'break', 'class', 'continue', 'def', 'del', 'elif', 'else', 'except',
    'finally', 'for', 'from', 'global', 'if', 'import', 'in', 'is', 'lambda',
    'nonlocal', 'not', 'or', 'pass', 'raise', 'return', 'try', 'while', 'with', 'yield'
}

# Python内置函数
PYTHON_BUILTINS = {
    'abs', 'all', 'any', 'ascii', 'bin', 'bool', 'breakpoint', 'bytearray',
    'bytes', 'callable', 'chr', 'classmethod', 'compile', 'complex', 'delattr',
    'dict', 'dir', 'divmod', 'enumerate', 'eval', 'exec', 'filter', 'float',
    'format', 'frozenset', 'getattr', 'globals', 'hasattr', 'hash', 'help',
    'hex', 'id', 'input', 'int', 'isinstance', 'issubclass', 'iter', 'len',
    'list', 'locals', 'map', 'max', 'memoryview', 'min', 'next', 'object',
    'oct', 'open', 'ord', 'pow', 'print', 'property', 'range', 'repr',
    'reversed', 'round', 'set', 'setattr', 'slice', 'sorted', 'staticmethod',
    'str', 'sum', 'super', 'tuple', 'type', 'vars', 'zip'
}

# 颜色定义
class SyntaxColors:
    """语法高亮颜色定义"""
    KEYWORD = RGBColor(0, 0, 255)       # 蓝色
    BUILTIN = RGBColor(139, 69, 19)     # 棕色
    STRING = RGBColor(163, 21, 21)      # 红色
    COMMENT = RGBColor(0, 128, 0)       # 绿色
    NUMBER = RGBColor(128, 0, 128)      # 紫色
    DECORATOR = RGBColor(100, 149, 237) # 草绿色
    NORMAL = RGBColor(0, 0, 0)          # 黑色

class CodeHighlighter:
    """
    代码高亮器，为Python代码添加语法高亮。

    该类使用python-docx库在Word文档中创建带语法高亮的代码块。
    支持以下语法元素的高亮：
    - 关键字（如def, class, if等）
    - 内置函数（如print, len等）
    - 字符串
    - 注释
    - 数字
    - 装饰器

    属性:
        style_config: StyleConfig实例，用于配置字体等样式
    """

    def __init__(self, style_config: Optional[StyleConfig] = None):
        """
        初始化代码高亮器。

        参数:
            style_config: 样式配置对象，可选。如果未提供则使用默认样式。
        """
        self.style_config = style_config or StyleConfig()
        self._compile_patterns()

    def _compile_patterns(self) -> None:
        """编译正则表达式模式"""
        # 字符串模式（支持单引号和双引号）
        self.string_pattern = re.compile(
            r'(?P<string>'
            r'([fbFB]?r?[rR]?""".*?""")|'
            r"([fbFB]?r?[rR]?'''.*?''')|"
            r'([fbFB]?r?[rR]?"[^"\n]*")|'
            r"([fbFB]?r?[rR]?'[^'\n]*')"
            r')',
            re.DOTALL
        )

        # 注释模式
        self.comment_pattern = re.compile(r'(?P<comment>#.*$)', re.MULTILINE)

        # 数字模式
        self.number_pattern = re.compile(
            r'(?P<number>\b[-+]?[0-9]*\.?[0-9]+([eE][-+]?[0-9]+)?\b|'
            r'\b0[xX][0-9a-fA-F]+\b|'
            r'\b0[oO][0-7]+\b|'
            r'\b0[bB][01]+\b)'
        )

        # 装饰器模式
        self.decorator_pattern = re.compile(r'(?P<decorator>@\w+)')

    def _highlight_code_line(self, line: str, run_func) -> None:
        """
        高亮单行代码。

        参数:
            line: 要高亮的代码行
            run_func: 用于创建run的函数，接受文本和颜色参数
        """
        # 按字符扫描以正确处理字符串和注释
        i = 0
        n = len(line)
        in_string = False
        string_char = None
        current_token = []

        while i < n:
            # 检查是否在字符串中
            if in_string:
                if line[i] == string_char and (i == 0 or line[i-1] != '\\'):
                    current_token.append(line[i])
                    run_func(''.join(current_token), SyntaxColors.STRING)
                    current_token = []
                    in_string = False
                else:
                    current_token.append(line[i])
                i += 1
                continue

            # 检查注释
            if line[i] == '#':
                if current_token:
                    self._highlight_normal_code(''.join(current_token), run_func)
                    current_token = []
                run_func(line[i:], SyntaxColors.COMMENT)
                break

            # 检查字符串开始
            if line[i] in '"\'':
                if current_token:
                    self._highlight_normal_code(''.join(current_token), run_func)
                    current_token = []
                string_char = line[i]
                # 检查三引号
                if i + 2 < n and line[i:i+3] == string_char * 3:
                    string_char *= 3
                    current_token.append(string_char)
                    i += 3
                else:
                    current_token.append(string_char)
                    i += 1
                in_string = True
                continue

            current_token.append(line[i])
            i += 1

        if current_token:
            self._highlight_normal_code(''.join(current_token), run_func)

    def _highlight_normal_code(self, text: str, run_func) -> None:
        """高亮普通代码（非字符串和注释）"""
        # 分割成token以处理关键字
        tokens = re.split(r'(\W+)', text)
        for token in tokens:
            if not token:
                continue
            if token in PYTHON_KEYWORDS:
                run_func(token, SyntaxColors.KEYWORD)
            elif token in PYTHON_BUILTINS:
                run_func(token, SyntaxColors.BUILTIN)
            elif token.startswith('@'):
                run_func(token, SyntaxColors.DECORATOR)
            elif re.match(r'^[-+]?[0-9]*\.?[0-9]+([eE][-+]?[0-9]+)?$', token):
                run_func(token, SyntaxColors.NUMBER)
            else:
                run_func(token, SyntaxColors.NORMAL)

    def add_code_block(
        self,
        document: Document,
        code: str,
        language: str = 'python',
        caption: Optional[str] = None
    ) -> None:
        """
        在文档中添加带语法高亮的代码块。

        参数:
            document: python-docx Document对象
            code: 要添加的代码
            language: 代码语言，目前只支持'python'
            caption: 代码块标题，可选
        """
        if caption:
            p = document.add_paragraph()
            p.add_run(caption).bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 创建表格来模拟代码块背景
        table = document.add_table(rows=1, cols=1)
        table.autofit = True
        cell = table.cell(0, 0)

        # 设置背景色
        shading_elm = cell._tc.get_or_add_tcPr()
        from docx.oxml.shared import OxmlElement, qn
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), self.style_config.code_background.lstrip('#'))
        shading_elm.append(shd)

        # 添加代码
        paragraph = cell.paragraphs[0]
        self._add_code_to_paragraph(paragraph, code, language)

    def _add_code_to_paragraph(
        self,
        paragraph: Paragraph,
        code: str,
        language: str = 'python'
    ) -> None:
        """将高亮代码添加到段落中"""
        lines = code.split('\n')

        for line in lines:
            if lines.index(line) > 0:
                paragraph.add_run('\n')

            def add_run(text: str, color: RGBColor) -> None:
                if text:
                    run = paragraph.add_run(text)
                    run.font.name = self.style_config.code_font
                    run.font.size = Pt(self.style_config.font_size)
                    run.font.color.rgb = color

            self._highlight_code_line(line, add_run)

class TableFormatter:
    """
    表格格式化器，用于在Word文档中创建和格式化表格。

    属性:
        style_config: StyleConfig实例，用于配置样式
    """

    def __init__(self, style_config: Optional[StyleConfig] = None):
        """
        初始化表格格式化器。

        参数:
            style_config: 样式配置对象，可选
        """
        self.style_config = style_config or StyleConfig()

    def create_table(
        self,
        document: Document,
        data: List[List[Any]],
        headers: Optional[List[str]] = None,
        caption: Optional[str] = None,
        style: str = 'Table Grid'
    ) -> Table:
        """
        在文档中创建表格。

        参数:
            document: python-docx Document对象
            data: 表格数据，二维列表
            headers: 表头列表，可选
            caption: 表格标题，可选
            style: 表格样式名称，默认为'Table Grid'

        返回:
            Table: 创建的表格对象
        """
        if caption:
            p = document.add_paragraph()
            p.add_run(caption).bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        rows = len(data)
        cols = len(data[0]) if rows > 0 else 0

        if headers:
            rows += 1

        table = document.add_table(rows=rows, cols=cols, style=style)

        # 填充表头
        if headers:
            for i, header in enumerate(headers):
                cell = table.cell(0, i)
                cell.text = str(header)
                # 加粗表头
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True

        # 填充数据
        start_row = 1 if headers else 0
        for i, row_data in enumerate(data):
            for j, cell_data in enumerate(row_data):
                cell = table.cell(start_row + i, j)
                cell.text = str(cell_data) if cell_data is not None else ''

        return table

    def create_parameter_table(
        self,
        document: Document,
        parameters: List[Dict[str, Any]],
        caption: str = "参数说明"
    ) -> Table:
        """
        创建参数说明表格。

        参数:
            document: python-docx Document对象
            parameters: 参数列表，每个参数是包含'name', 'type', 'description', 'default'等键的字典
            caption: 表格标题，默认为"参数说明"

        返回:
            Table: 创建的表格对象
        """
        headers = ["名称", "类型", "说明", "默认值"]
        data = []
        for param in parameters:
            data.append([
                param.get('name', ''),
                param.get('type', ''),
                param.get('description', ''),
                param.get('default', '')
            ])
        return self.create_table(document, data, headers, caption)

    def create_method_summary_table(
        self,
        document: Document,
        methods: List[Dict[str, Any]],
        caption: str = "方法摘要"
    ) -> Table:
        """
        创建方法摘要表格。

        参数:
            document: python-docx Document对象
            methods: 方法列表，每个方法是包含'name', 'signature', 'description'等键的字典
            caption: 表格标题，默认为"方法摘要"

        返回:
            Table: 创建的表格对象
        """
        headers = ["方法", "签名", "说明"]
        data = []
        for method in methods:
            data.append([
                method.get('name', ''),
                method.get('signature', ''),
                method.get('description', '')
            ])
        return self.create_table(document, data, headers, caption)

class ListFormatter:
    """
    列表格式化器，用于在Word文档中创建有序和无序列表。

    属性:
        style_config: StyleConfig实例，用于配置样式
    """

    def __init__(self, style_config: Optional[StyleConfig] = None):
        """
        初始化列表格式化器。

        参数:
            style_config: 样式配置对象，可选
        """
        self.style_config = style_config or StyleConfig()

    def create_bullet_list(
        self,
        document: Document,
        items: List[str],
        level: int = 0
    ) -> None:
        """
        创建无序列表。

        参数:
            document: python-docx Document对象
            items: 列表项内容
            level: 缩进级别，默认为0
        """
        for item in items:
            p = document.add_paragraph()
            p.style = f'List Bullet {level + 1}' if level > 0 else 'List Bullet'
            p.paragraph_format.left_indent = Inches(0.25 * level)
            p.add_run(str(item))

    def create_numbered_list(
        self,
        document: Document,
        items: List[str],
        start_number: int = 1,
        level: int = 0
    ) -> None:
        """
        创建有序列表。

        参数:
            document: python-docx Document对象
            items: 列表项内容
            start_number: 起始编号，默认为1
            level: 缩进级别，默认为0
        """
        for i, item in enumerate(items, start=start_number):
            p = document.add_paragraph()
            p.style = f'List Number {level + 1}' if level > 0 else 'List Number'
            p.paragraph_format.left_indent = Inches(0.25 * level)
            p.add_run(f"{item}")

    def create_nested_list(
        self,
        document: Document,
        items: List[Union[str, List[Any]]],
        numbered: bool = False
    ) -> None:
        """
        创建嵌套列表。

        参数:
            document: python-docx Document对象
            items: 嵌套的列表项，可以是字符串或子列表
            numbered: 是否使用有序列表，默认为False
        """
        for item in items:
            if isinstance(item, (list, tuple)):
                # 子列表，增加缩进级别
                if numbered:
                    self.create_numbered_list(document, item, level=1)
                else:
                    self.create_bullet_list(document, item, level=1)
            else:
                if numbered:
                    self.create_numbered_list(document, [item], level=0)
                else:
                    self.create_bullet_list(document, [item], level=0)

class ContentFormatter:
    """
    内容格式化器，整合各种格式化功能的入口类。

    该类提供统一的接口来访问代码高亮、表格和列表格式化功能。

    属性:
        style_config: StyleConfig实例，用于配置样式
        code_highlighter: CodeHighlighter实例
        table_formatter: TableFormatter实例
        list_formatter: ListFormatter实例
    """

    def __init__(self, style_config: Optional[StyleConfig] = None):
        """
        初始化内容格式化器。

        参数:
            style_config: 样式配置对象，可选
        """
        self.style_config = style_config or StyleConfig()
        self.code_highlighter = CodeHighlighter(self.style_config)
        self.table_formatter = TableFormatter(self.style_config)
        self.list_formatter = ListFormatter(self.style_config)

    def add_heading(
        self,
        document: Document,
        text: str,
        level: int = 1
    ) -> Paragraph:
        """
        添加标题。

        参数:
            document: python-docx Document对象
            text: 标题文本
            level: 标题级别，1-9，默认为1

        返回:
            Paragraph: 创建的标题段落对象
        """
        paragraph = document.add_heading(text, level=level)
        return paragraph

    def add_paragraph(
        self,
        document: Document,
        text: str,
        bold: bool = False,
        italic: bool = False,
        alignment: Optional[WD_ALIGN_PARAGRAPH] = None
    ) -> Paragraph:
        """
        添加段落。

        参数:
            document: python-docx Document对象
            text: 段落文本
            bold: 是否加粗，默认为False
            italic: 是否斜体，默认为False
            alignment: 对齐方式，可选

        返回:
            Paragraph: 创建的段落对象
        """
        paragraph = document.add_paragraph()
        run = paragraph.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.name = self.style_config.font_family
        run.font.size = Pt(self.style_config.font_size)

        if alignment:
            paragraph.alignment = alignment

        paragraph.paragraph_format.line_spacing = self.style_config.line_spacing
        paragraph.paragraph_format.space_after = Pt(self.style_config.paragraph_spacing)

        return paragraph

    def add_code_block(
        self,
        document: Document,
        code: str,
        language: str = 'python',
        caption: Optional[str] = None
    ) -> None:
        """添加代码块的便捷方法"""
        self.code_highlighter.add_code_block(document, code, language, caption)

    def create_table(
        self,
        document: Document,
        data: List[List[Any]],
        headers: Optional[List[str]] = None,
        caption: Optional[str] = None,
        style: str = 'Table Grid'
    ) -> Table:
        """创建表格的便捷方法"""
        return self.table_formatter.create_table(document, data, headers, caption, style)

    def create_bullet_list(
        self,
        document: Document,
        items: List[str],
        level: int = 0
    ) -> None:
        """创建无序列表的便捷方法"""
        self.list_formatter.create_bullet_list(document, items, level)

    def create_numbered_list(
        self,
        document: Document,
        items: List[str],
        start_number: int = 1,
        level: int = 0
    ) -> None:
        """创建有序列表的便捷方法"""
        self.list_formatter.create_numbered_list(document, items, start_number, level)
