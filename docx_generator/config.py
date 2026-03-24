"""
配置管理模块，使用Pydantic定义配置模型并处理配置加载。

该模块提供以下功能：
- 样式配置：字体、颜色、间距等
- 输出配置：输出目录、文件命名规则等
- 模板配置：模板路径、主题等
- 配置加载：从文件或环境变量加载配置

使用示例：
    >>> from docx_generator.config import load_config
    >>> config = load_config('config.toml')
    >>> print(config.style.font_family)
    'Arial'
"""

import os
from pathlib import Path
from typing import Optional, Dict, Any, Literal
from pydantic import BaseModel, Field, field_validator, ValidationError

# 样式类型定义
FontStyle = Literal['normal', 'italic']
FontWeight = Literal['normal', 'bold']
ColorScheme = Literal['light', 'dark', 'custom']

class StyleConfig(BaseModel):
    """
    样式配置模型，定义文档的视觉样式。

    属性:
        font_family: 主要字体家族，默认为'Arial'
        heading_font: 标题字体，默认为'Arial'
        code_font: 代码字体，默认为'Courier New'
        font_size: 正文字体大小（磅），默认为11
        heading_size: 标题字体大小（磅），默认为14
        subheading_size: 子标题字体大小（磅），默认为12
        line_spacing: 行间距，默认为1.15
        paragraph_spacing: 段落间距（磅），默认为6
        margin: 页面边距（英寸），默认为{'top': 1, 'bottom': 1, 'left': 1, 'right': 1}
        color_scheme: 颜色方案，可选值为'light'、'dark'、'custom'
        primary_color: 主色调，默认为'#2E75B6'
        secondary_color: 辅助色，默认为'#404040'
        code_background: 代码块背景色，默认为'#F5F5F5'
    """

    font_family: str = Field(default='Arial', description="主要字体家族")
    heading_font: str = Field(default='Arial', description="标题字体")
    code_font: str = Field(default='Courier New', description="代码字体")
    font_size: int = Field(default=11, description="正文字体大小（磅）", ge=6, le=72)
    heading_size: int = Field(default=14, description="标题字体大小（磅）", ge=6, le=72)
    subheading_size: int = Field(default=12, description="子标题字体大小（磅）", ge=6, le=72)
    line_spacing: float = Field(default=1.15, description="行间距", ge=0.5, le=3.0)
    paragraph_spacing: int = Field(default=6, description="段落间距（磅）", ge=0, le=100)
    margin: Dict[str, float] = Field(
        default_factory=lambda: {'top': 1, 'bottom': 1, 'left': 1, 'right': 1},
        description="页面边距（英寸）"
    )
    color_scheme: ColorScheme = Field(default='light', description="颜色方案")
    primary_color: str = Field(default='#2E75B6', description="主色调")
    secondary_color: str = Field(default='#404040', description="辅助色")
    code_background: str = Field(default='#F5F5F5', description="代码块背景色")

    @field_validator('primary_color', 'secondary_color', 'code_background')
    def validate_hex_color(cls, v: str) -> str:
        """验证十六进制颜色格式"""
        import re
        hex_pattern = r'^#[0-9A-Fa-f]{6}$'
        if not re.match(hex_pattern, v):
            raise ValueError(f"无效的十六进制颜色格式: {v}，应为 #RRGGBB")
        return v

    @field_validator('margin')
    def validate_margin(cls, v: Dict[str, float]) -> Dict[str, float]:
        """验证边距配置"""
        required_keys = ['top', 'bottom', 'left', 'right']
        if not all(key in v for key in required_keys):
            raise ValueError(f"边距配置必须包含以下键: {required_keys}")
        return v

class OutputConfig(BaseModel):
    """
    输出配置模型，定义输出文件的相关设置。

    属性:
        output_dir: 输出目录路径，默认为'docs'
        file_name_pattern: 文件名模式，支持变量如{name}、{date}，默认为'{name}_documentation'
        date_format: 日期格式，默认为'%Y%m%d'
        auto_save: 是否自动保存，默认为True
        confirm_overwrite: 是否确认覆盖现有文件，默认为True
        include_timestamp: 是否在文件名中包含时间戳，默认为False
        max_file_size: 最大文件大小（MB），超过时拆分文档，默认为10
    """

    output_dir: str = Field(default='docs', description="输出目录路径")
    file_name_pattern: str = Field(
        default='{name}_documentation',
        description="文件名模式，支持变量如{name}、{date}"
    )
    date_format: str = Field(default='%Y%m%d', description="日期格式")
    auto_save: bool = Field(default=True, description="是否自动保存")
    confirm_overwrite: bool = Field(default=True, description="是否确认覆盖现有文件")
    include_timestamp: bool = Field(default=False, description="是否在文件名中包含时间戳")
    max_file_size: int = Field(default=10, description="最大文件大小（MB），超过时拆分文档", ge=1)

    @field_validator('output_dir')
    def validate_output_dir(cls, v: str) -> str:
        """验证输出目录，如果不存在则创建"""
        path = Path(v)
        if not path.exists():
            try:
                path.mkdir(parents=True, exist_ok=True)
            except OSError as e:
                raise ValueError(f"无法创建输出目录 {v}: {e}")
        return v

class TemplateConfig(BaseModel):
    """
    模板配置模型，定义文档模板的相关设置。

    属性:
        template_path: 模板文件路径，可选
        theme: 主题名称，可选值为'professional'、'modern'、'minimal'，默认为'professional'
        cover_page_template: 封面页模板路径，可选
        toc_template: 目录模板路径，可选
        chapter_template: 章节模板路径，可选
        custom_styles: 自定义样式字典，可选
    """

    template_path: Optional[str] = Field(default=None, description="模板文件路径")
    theme: Literal['professional', 'modern', 'minimal'] = Field(
        default='professional',
        description="主题名称"
    )
    cover_page_template: Optional[str] = Field(default=None, description="封面页模板路径")
    toc_template: Optional[str] = Field(default=None, description="目录模板路径")
    chapter_template: Optional[str] = Field(default=None, description="章节模板路径")
    custom_styles: Optional[Dict[str, Any]] = Field(default=None, description="自定义样式")

class DocxConfig(BaseModel):
    """
    完整的文档生成配置模型，包含所有子配置。

    属性:
        style: 样式配置
        output: 输出配置
        template: 模板配置
        include_private: 是否包含私有成员（下划线开头），默认为False
        include_dunder: 是否包含双下划线方法，默认为False
        include_source_code: 是否在文档中包含源代码，默认为True
        generate_toc: 是否生成目录，默认为True
        generate_cover: 是否生成封面，默认为True
        generate_index: 是否生成索引，默认为False
        log_level: 日志级别，可选值为'DEBUG'、'INFO'、'WARNING'、'ERROR'，默认为'INFO'
    """

    style: StyleConfig = Field(default_factory=StyleConfig, description="样式配置")
    output: OutputConfig = Field(default_factory=OutputConfig, description="输出配置")
    template: TemplateConfig = Field(default_factory=TemplateConfig, description="模板配置")
    include_private: bool = Field(default=False, description="是否包含私有成员（下划线开头）")
    include_dunder: bool = Field(default=False, description="是否包含双下划线方法")
    include_source_code: bool = Field(default=True, description="是否在文档中包含源代码")
    generate_toc: bool = Field(default=True, description="是否生成目录")
    generate_cover: bool = Field(default=True, description="是否生成封面")
    generate_index: bool = Field(default=False, description="是否生成索引")
    log_level: Literal['DEBUG', 'INFO', 'WARNING', 'ERROR'] = Field(
        default='INFO',
        description="日志级别"
    )

    def update_from_dict(self, config_dict: Dict[str, Any]) -> None:
        """从字典更新配置"""
        for key, value in config_dict.items():
            if hasattr(self, key):
                if isinstance(getattr(self, key), BaseModel) and isinstance(value, dict):
                    getattr(self, key).model_validate(value)
                else:
                    setattr(self, key, value)

    def save_to_file(self, file_path: str) -> None:
        """将配置保存到TOML文件"""
        import toml
        config_dict = self.model_dump()
        with open(file_path, 'w', encoding='utf-8') as f:
            toml.dump(config_dict, f)

# 默认配置实例
DEFAULT_CONFIG = DocxConfig()

def load_config(file_path: Optional[str] = None) -> DocxConfig:
    """
    从文件加载配置，如果未指定文件则返回默认配置。

    参数:
        file_path: 配置文件路径，支持TOML格式。如果为None则返回默认配置。

    返回:
        DocxConfig: 加载后的配置对象

    异常:
        FileNotFoundError: 如果指定的配置文件不存在
        ValidationError: 如果配置文件内容无效
    """
    if file_path is None:
        return DocxConfig()

    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"配置文件不存在: {file_path}")

    import toml
    with open(file_path, 'r', encoding='utf-8') as f:
        config_dict = toml.load(f)

    try:
        return DocxConfig(**config_dict)
    except ValidationError as e:
        raise ValueError(f"配置文件格式无效: {e}")

def load_config_from_env() -> DocxConfig:
    """
    从环境变量加载配置。

    环境变量前缀为'DOCSMITH_DOCX_'，例如:
    - DOCSMITH_DOCX_STYLE_FONT_FAMILY
    - DOCSMITH_DOCX_OUTPUT_OUTPUT_DIR

    返回:
        DocxConfig: 从环境变量加载的配置对象
    """
    env_config: Dict[str, Any] = {}
    prefix = 'DOCSMITH_DOCX_'

    for key, value in os.environ.items():
        if key.startswith(prefix):
            config_key = key[len(prefix):].lower()
            parts = config_key.split('_', 1)
            if len(parts) == 2:
                section, setting = parts
                if section not in env_config:
                    env_config[section] = {}
                env_config[section][setting] = value

    return DocxConfig(**env_config)
