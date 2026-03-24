"""
模板管理器模块，管理文档模板、样式配置和主题切换。

该模块提供以下功能：
- 模板加载和管理
- 主题配置和切换
- 样式自定义
- 模板验证

使用示例：
    >>> from docx_generator.template_manager import TemplateManager
    >>> manager = TemplateManager()
    >>> manager.apply_theme('modern')
    >>> template = manager.get_template('cover')
"""

import os
import shutil
from pathlib import Path
from typing import Dict, Any, Optional, List, Literal
from dataclasses import dataclass
from enum import Enum

from docx_generator.config import StyleConfig, TemplateConfig

class ThemeType(Enum):
    """主题类型枚举"""
    PROFESSIONAL = 'professional'
    MODERN = 'modern'
    MINIMAL = 'minimal'

@dataclass
class Theme:
    """
    主题配置数据类。

    属性:
        name: 主题名称
        style_config: 样式配置
        description: 主题描述
        preview_image: 预览图片路径，可选
    """
    name: str
    style_config: StyleConfig
    description: str = ""
    preview_image: Optional[str] = None

class TemplateNotFoundError(Exception):
    """模板未找到异常"""
    pass

class ThemeNotFoundError(Exception):
    """主题未找到异常"""
    pass

class TemplateManager:
    """
    模板管理器，负责管理文档模板、主题和样式配置。

    该类提供模板的加载、保存、验证和主题切换功能。
    支持内置主题和自定义模板的混合使用。

    属性:
        template_config: TemplateConfig实例，模板配置
        style_config: StyleConfig实例，当前样式配置
        templates_dir: 模板目录路径
        themes: 可用主题字典
        current_theme: 当前应用的主题
    """

    def __init__(
        self,
        template_config: Optional[TemplateConfig] = None,
        style_config: Optional[StyleConfig] = None,
        templates_dir: Optional[str] = None
    ):
        """
        初始化模板管理器。

        参数:
            template_config: 模板配置对象，可选
            style_config: 样式配置对象，可选
            templates_dir: 模板目录路径，可选，默认为'./templates'
        """
        self.template_config = template_config or TemplateConfig()
        self.style_config = style_config or StyleConfig()
        self.templates_dir = Path(templates_dir or './templates')
        self._ensure_templates_dir()
        self.themes: Dict[str, Theme] = self._load_builtin_themes()
        self.current_theme: str = self.template_config.theme
        self._custom_templates: Dict[str, Dict[str, Any]] = {}
        self._load_custom_templates()

    def _ensure_templates_dir(self) -> None:
        """确保模板目录存在"""
        if not self.templates_dir.exists():
            self.templates_dir.mkdir(parents=True, exist_ok=True)

    def _load_builtin_themes(self) -> Dict[str, Theme]:
        """加载内置主题配置"""
        return {
            'professional': Theme(
                name='professional',
                style_config=StyleConfig(
                    font_family='Arial',
                    heading_font='Arial',
                    code_font='Courier New',
                    primary_color='#2E75B6',
                    secondary_color='#404040',
                    color_scheme='light'
                ),
                description='专业商务风格，适合正式文档'
            ),
            'modern': Theme(
                name='modern',
                style_config=StyleConfig(
                    font_family='Calibri',
                    heading_font='Calibri',
                    code_font='Consolas',
                    primary_color='#00B294',
                    secondary_color='#555555',
                    color_scheme='light'
                ),
                description='现代简约风格，适合技术文档'
            ),
            'minimal': Theme(
                name='minimal',
                style_config=StyleConfig(
                    font_family='Georgia',
                    heading_font='Georgia',
                    code_font='Consolas',
                    primary_color='#333333',
                    secondary_color='#666666',
                    color_scheme='light'
                ),
                description='极简风格，突出内容本身'
            )
        }

    def _load_custom_templates(self) -> None:
        """从模板目录加载自定义模板"""
        template_files = list(self.templates_dir.glob('*.docx')) + \
                       list(self.templates_dir.glob('*.dotx'))

        for template_file in template_files:
            template_name = template_file.stem
            self._custom_templates[template_name] = {
                'path': str(template_file),
                'name': template_name,
                'type': 'custom'
            }

    def get_available_themes(self) -> List[str]:
        """
        获取所有可用主题名称列表。

        返回:
            List[str]: 主题名称列表
        """
        return list(self.themes.keys())

    def get_theme(self, theme_name: str) -> Theme:
        """
        获取指定主题的配置。

        参数:
            theme_name: 主题名称

        返回:
            Theme: 主题配置对象

        异常:
            ThemeNotFoundError: 如果主题不存在
        """
        if theme_name not in self.themes:
            raise ThemeNotFoundError(f"主题不存在: {theme_name}，可用主题: {list(self.themes.keys())}")
        return self.themes[theme_name]

    def apply_theme(self, theme_name: str) -> StyleConfig:
        """
        应用指定主题，返回对应的样式配置。

        参数:
            theme_name: 主题名称

        返回:
            StyleConfig: 主题对应的样式配置

        异常:
            ThemeNotFoundError: 如果主题不存在
        """
        theme = self.get_theme(theme_name)
        self.current_theme = theme_name
        self.style_config = theme.style_config
        return self.style_config

    def get_available_templates(self) -> List[str]:
        """
        获取所有可用模板名称列表。

        返回:
            List[str]: 模板名称列表
        """
        builtin_templates = ['cover', 'toc', 'chapter']
        custom_templates = list(self._custom_templates.keys())
        return builtin_templates + custom_templates

    def get_template(self, template_name: str) -> Optional[str]:
        """
        获取指定模板的文件路径。

        支持内置模板和自定义模板。自定义模板优先级高于内置模板。

        参数:
            template_name: 模板名称

        返回:
            Optional[str]: 模板文件路径，如果模板不存在且没有配置则返回None

        异常:
            TemplateNotFoundError: 如果模板文件不存在但已配置了模板路径
        """
        # 首先检查配置中是否指定了特定模板
        config_template_map = {
            'cover': self.template_config.cover_page_template,
            'toc': self.template_config.toc_template,
            'chapter': self.template_config.chapter_template
        }

        if template_name in config_template_map and config_template_map[template_name]:
            template_path = Path(config_template_map[template_name])
            if not template_path.exists():
                raise TemplateNotFoundError(f"配置的模板文件不存在: {template_path}")
            return str(template_path)

        # 检查自定义模板
        if template_name in self._custom_templates:
            return self._custom_templates[template_name]['path']

        # 检查全局模板
        if self.template_config.template_path:
            template_path = Path(self.template_config.template_path)
            if not template_path.exists():
                raise TemplateNotFoundError(f"全局模板文件不存在: {template_path}")
            return str(template_path)

        return None

    def register_template(
        self,
        template_name: str,
        template_path: str,
        overwrite: bool = False
    ) -> None:
        """
        注册自定义模板。

        将自定义模板复制到模板目录并注册。

        参数:
            template_name: 模板名称
            template_path: 模板文件路径
            overwrite: 是否覆盖已存在的同名模板，默认为False

        异常:
            FileNotFoundError: 如果模板文件不存在
            ValueError: 如果模板已存在且overwrite为False
        """
        source_path = Path(template_path)
        if not source_path.exists():
            raise FileNotFoundError(f"模板文件不存在: {template_path}")

        if template_name in self._custom_templates and not overwrite:
            raise ValueError(f"模板已存在: {template_name}，使用overwrite=True覆盖")

        # 复制到模板目录
        dest_path = self.templates_dir / f"{template_name}{source_path.suffix}"
        shutil.copy2(source_path, dest_path)

        # 注册模板
        self._custom_templates[template_name] = {
            'path': str(dest_path),
            'name': template_name,
            'type': 'custom',
            'original_path': template_path
        }

    def unregister_template(self, template_name: str) -> None:
        """
        注销自定义模板。

        参数:
            template_name: 要注销的模板名称

        异常:
            ValueError: 如果尝试注销内置模板或模板不存在
        """
        if template_name in ['cover', 'toc', 'chapter']:
            raise ValueError(f"不能注销内置模板: {template_name}")

        if template_name not in self._custom_templates:
            raise ValueError(f"模板不存在: {template_name}")

        # 从模板目录删除文件
        template_info = self._custom_templates[template_name]
        template_path = Path(template_info['path'])
        if template_path.exists():
            template_path.unlink()

        del self._custom_templates[template_name]

    def create_custom_theme(
        self,
        theme_name: str,
        style_config: StyleConfig,
        description: str = "",
        overwrite: bool = False
    ) -> None:
        """
        创建自定义主题。

        参数:
            theme_name: 主题名称
            style_config: 样式配置
            description: 主题描述，可选
            overwrite: 是否覆盖已存在的同名主题，默认为False

        异常:
            ValueError: 如果主题已存在且overwrite为False
        """
        if theme_name in self.themes and not overwrite:
            raise ValueError(f"主题已存在: {theme_name}，使用overwrite=True覆盖")

        self.themes[theme_name] = Theme(
            name=theme_name,
            style_config=style_config,
            description=description
        )

    def delete_custom_theme(self, theme_name: str) -> None:
        """
        删除自定义主题。

        参数:
            theme_name: 要删除的主题名称

        异常:
            ValueError: 如果尝试删除内置主题或主题不存在
        """
        builtin_themes = ['professional', 'modern', 'minimal']
        if theme_name in builtin_themes:
            raise ValueError(f"不能删除内置主题: {theme_name}")

        if theme_name not in self.themes:
            raise ValueError(f"主题不存在: {theme_name}")

        del self.themes[theme_name]

    def export_theme(self, theme_name: str, output_path: str) -> None:
        """
        导出主题配置到文件。

        参数:
            theme_name: 要导出的主题名称
            output_path: 输出文件路径

        异常:
            ThemeNotFoundError: 如果主题不存在
        """
        theme = self.get_theme(theme_name)
        output_path = Path(output_path)

        import toml
        config_dict = {
            'name': theme.name,
            'description': theme.description,
            'style_config': theme.style_config.model_dump()
        }

        with open(output_path, 'w', encoding='utf-8') as f:
            toml.dump(config_dict, f)

    def import_theme(self, theme_path: str, overwrite: bool = False) -> str:
        """
        从文件导入主题配置。

        参数:
            theme_path: 主题配置文件路径
            overwrite: 是否覆盖已存在的同名主题，默认为False

        返回:
            str: 导入的主题名称

        异常:
            FileNotFoundError: 如果主题配置文件不存在
            ValueError: 如果主题已存在且overwrite为False
        """
        theme_path = Path(theme_path)
        if not theme_path.exists():
            raise FileNotFoundError(f"主题配置文件不存在: {theme_path}")

        import toml
        with open(theme_path, 'r', encoding='utf-8') as f:
            config_dict = toml.load(f)

        theme_name = config_dict.get('name', theme_path.stem)

        if theme_name in self.themes and not overwrite:
            raise ValueError(f"主题已存在: {theme_name}，使用overwrite=True覆盖")

        style_config = StyleConfig(**config_dict.get('style_config', {}))

        self.themes[theme_name] = Theme(
            name=theme_name,
            style_config=style_config,
            description=config_dict.get('description', '')
        )

        return theme_name

    def get_current_style(self) -> StyleConfig:
        """
        获取当前应用的样式配置。

        返回:
            StyleConfig: 当前的样式配置
        """
        return self.style_config

    def update_style(self, **kwargs) -> None:
        """
        更新当前样式配置。

        参数:
            **kwargs: 要更新的样式配置键值对

        示例:
            >>> manager.update_style(font_family='Times New Roman', font_size=12)
        """
        current_dict = self.style_config.model_dump()
        current_dict.update(kwargs)
        self.style_config = StyleConfig(**current_dict)

    def validate_template(self, template_path: str) -> bool:
        """
        验证模板文件是否有效。

        检查模板文件是否存在且格式正确。

        参数:
            template_path: 模板文件路径

        返回:
            bool: 模板有效返回True，否则返回False
        """
        path = Path(template_path)
        if not path.exists():
            return False

        if path.suffix.lower() not in ['.docx', '.dotx']:
            return False

        # 尝试验证文档格式
        try:
            from docx import Document
            doc = Document(template_path)
            # 基本验证：文档至少包含一个段落或表格
            return len(doc.paragraphs) > 0 or len(doc.tables) > 0
        except Exception:
            return False

    def get_template_info(self, template_name: str) -> Dict[str, Any]:
        """
        获取模板的详细信息。

        参数:
            template_name: 模板名称

        返回:
            Dict[str, Any]: 模板信息字典，包含名称、路径、类型等

        异常:
            ValueError: 如果模板不存在
        """
        if template_name in self._custom_templates:
            return self._custom_templates[template_name].copy()

        builtin_info = {
            'cover': {
                'name': 'cover',
                'type': 'builtin',
                'description': '内置封面页模板',
                'path': None
            },
            'toc': {
                'name': 'toc',
                'type': 'builtin',
                'description': '内置目录模板',
                'path': None
            },
            'chapter': {
                'name': 'chapter',
                'type': 'builtin',
                'description': '内置章节模板',
                'path': None
            }
        }

        if template_name in builtin_info:
            return builtin_info[template_name]

        raise ValueError(f"模板不存在: {template_name}")

    def list_custom_templates(self) -> List[Dict[str, Any]]:
        """
        列出所有自定义模板。

        返回:
            List[Dict[str, Any]]: 自定义模板信息列表
        """
        return [info.copy() for info in self._custom_templates.values()]

    def list_themes(self) -> List[Dict[str, Any]]:
        """
        列出所有可用主题。

        返回:
            List[Dict[str, Any]]: 主题信息列表
        """
        theme_list = []
        for name, theme in self.themes.items():
            theme_list.append({
                'name': name,
                'description': theme.description,
                'is_builtin': name in ['professional', 'modern', 'minimal'],
                'is_current': name == self.current_theme
            })
        return theme_list
