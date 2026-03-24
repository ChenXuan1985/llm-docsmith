"""Docx Generator - Word document generation for Python API documentation.

This package provides comprehensive functionality for generating Word documents
from Python source code documentation. It includes:

- Document building from Python files or source code
- Template management with customizable styles
- Content formatting for code blocks, tables, and lists
- Configuration management with validation
- Error handling with detailed exception hierarchy

Example:
    Basic usage to generate documentation from a Python file:

    >>> from docx_generator import DocumentBuilder, DocxGeneratorConfig
    >>> config = DocxGeneratorConfig(cover_title="My API Documentation")
    >>> builder = DocumentBuilder(config)
    >>> builder.build_from_file("my_module.py", "output.docx")

    Or from source code directly:

    >>> source_code = '''
    ... def hello(name: str) -> str:
    ...     \"\"\"Greet someone.\"\"\"
    ...     return f"Hello, {name}!"
    ... '''
    >>> builder.build_from_source(source_code, "greeting_module", "output.docx")
"""

from __future__ import annotations

# Configuration classes
from .config import (
    DocxGeneratorConfig,
    FontConfig,
    ParagraphStyle,
    HeadingStyle,
    CodeStyle,
    TableStyle,
    PageConfig,
    GenerationOptions,
)

# Error classes
from .errors import (
    DocxGeneratorError,
    ConfigurationError,
    TemplateError,
    FormattingError,
    ParsingError,
    DocumentBuildError,
    FileOperationError,
    ValidationError,
    NotInitializedError,
)

# Utility functions
from .utils import (
    validate_rgb_color,
    validate_file_path,
    ensure_directory,
    safe_read_file,
    truncate_string,
)

# Template management
from .template_manager import (
    TemplateManager,
    CoverPageData,
    FontApplicator,
    ParagraphStyleApplicator,
    StyleApplicator,
    DefaultTemplateFactory,
)

# Content formatting
from .formatter import (
    ContentFormatter,
    ContentElement,
    FunctionInfo,
    ClassInfo,
    ParameterInfo,
    CodeBlock,
    FormattedText,
)

# Document building
from .document_builder import (
    DocumentBuilder,
    PythonCodeParser,
    ModuleInfo,
    BatchDocumentBuilder,
)

# Version information
__version__ = "0.1.0"
__author__ = "llm-docsmith"
__license__ = "MIT"

# Public API exports
__all__ = [
    # Configuration
    "DocxGeneratorConfig",
    "FontConfig",
    "ParagraphStyle",
    "HeadingStyle",
    "CodeStyle",
    "TableStyle",
    "PageConfig",
    "GenerationOptions",
    # Errors
    "DocxGeneratorError",
    "ConfigurationError",
    "TemplateError",
    "FormattingError",
    "ParsingError",
    "DocumentBuildError",
    "FileOperationError",
    "ValidationError",
    "NotInitializedError",
    # Utilities
    "validate_rgb_color",
    "validate_file_path",
    "ensure_directory",
    "safe_read_file",
    "truncate_string",
    # Template Management
    "TemplateManager",
    "CoverPageData",
    "FontApplicator",
    "ParagraphStyleApplicator",
    "StyleApplicator",
    "DefaultTemplateFactory",
    # Formatting
    "ContentFormatter",
    "ContentElement",
    "FunctionInfo",
    "ClassInfo",
    "ParameterInfo",
    "CodeBlock",
    "FormattedText",
    # Document Building
    "DocumentBuilder",
    "PythonCodeParser",
    "ModuleInfo",
    "BatchDocumentBuilder",
]


def generate_documentation(
    source: str,
    output_path: str,
    title: str = "API Documentation",
    **kwargs,
) -> str:
    """Convenience function to generate documentation from Python source.

    This is a high-level convenience function that creates a DocumentBuilder
    with default configuration and generates documentation.

    Args:
        source: Python source code or path to Python file
        output_path: Path where to save the generated document
        title: Title for the documentation
        **kwargs: Additional configuration options

    Returns:
        Path to the generated document

    Example:
        >>> generate_documentation(
        ...     source="my_module.py",
        ...     output_path="docs/api.docx",
        ...     title="My Module API",
        ... )
        'docs/api.docx'
    """
    from pathlib import Path

    config = DocxGeneratorConfig(cover_title=title, **kwargs)
    builder = DocumentBuilder(config)

    source_path = Path(source)
    if source_path.exists() and source_path.suffix == ".py":
        builder.build_from_file(source_path, output_path)
    else:
        builder.build_from_source(source, "module", output_path)

    return str(output_path)


def create_default_template(
    template_type: str,
    output_path: str,
    title: str = "Documentation",
) -> str:
    """Create a default template for documentation.

    Args:
        template_type: Type of template ('api', 'spec', or 'guide')
        output_path: Path where to save the template
        title: Title for the template

    Returns:
        Path to the created template

    Raises:
        ValueError: If template_type is not recognized

    Example:
        >>> create_default_template("api", "templates/api.docx", "My API")
        'templates/api.docx'
    """
    output_path = Path(output_path)

    if template_type == "api":
        DefaultTemplateFactory.create_api_document_template(output_path, title)
    elif template_type == "spec":
        DefaultTemplateFactory.create_technical_spec_template(output_path, title)
    elif template_type == "guide":
        DefaultTemplateFactory.create_user_guide_template(output_path, title)
    else:
        raise ValueError(f"Unknown template type: {template_type}")

    return str(output_path)
