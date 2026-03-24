"""Document builder for generating Word documents from Python code.

This module provides functionality for building complete Word documents
from Python source code, extracting documentation and creating
structured API documentation.
"""

from __future__ import annotations

import ast
import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from docx import Document
from docx.shared import Inches

from .config import DocxGeneratorConfig, GenerationOptions
from .template_manager import TemplateManager, CoverPageData
from .formatter import (
    ContentFormatter,
    FunctionInfo,
    ClassInfo,
    ParameterInfo,
    CodeBlock,
)
from .errors import DocumentBuildError, ParsingError, FileOperationError
from .utils import validate_file_path, ensure_directory, safe_read_file

logger = logging.getLogger(__name__)


@dataclass
class ModuleInfo:
    """Information about a Python module.

    Attributes:
        name: Module name
        docstring: Module docstring
        functions: List of functions in the module
        classes: List of classes in the module
        imports: List of imports
        file_path: Path to the source file
    """

    name: str
    docstring: str = ""
    functions: list[FunctionInfo] = field(default_factory=list)
    classes: list[ClassInfo] = field(default_factory=list)
    imports: list[str] = field(default_factory=list)
    file_path: Path | None = None


class PythonCodeParser:
    """Parser for extracting documentation from Python source code.

    This class parses Python source files and extracts structured
    information about functions, classes, and their documentation.
    """

    def parse_file(self, file_path: Path) -> ModuleInfo:
        """Parse a Python file and extract documentation.

        Args:
            file_path: Path to the Python file

        Returns:
            ModuleInfo containing extracted information

        Raises:
            ParsingError: If parsing fails
        """
        try:
            source = safe_read_file(file_path)
            return self.parse_source(source, file_path.stem, file_path)
        except Exception as e:
            raise ParsingError(
                f"Failed to parse file: {e}",
                file_path=file_path,
            ) from e

    def parse_source(
        self,
        source: str,
        module_name: str = "module",
        file_path: Path | None = None,
    ) -> ModuleInfo:
        """Parse Python source code and extract documentation.

        Args:
            source: Python source code
            module_name: Name of the module
            file_path: Optional path to the source file

        Returns:
            ModuleInfo containing extracted information

        Raises:
            ParsingError: If parsing fails
        """
        try:
            tree = ast.parse(source)
        except SyntaxError as e:
            raise ParsingError(
                f"Syntax error in source: {e}",
                file_path=file_path,
                details={"line": e.lineno, "column": e.offset},
            ) from e

        module_info = ModuleInfo(
            name=module_name,
            file_path=file_path,
        )

        # Extract module docstring
        if ast.get_docstring(tree):
            module_info.docstring = ast.get_docstring(tree)

        # Process top-level nodes
        for node in ast.iter_child_nodes(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    module_info.imports.append(alias.name)
            elif isinstance(node, ast.ImportFrom):
                module = node.module or ""
                names = [alias.name for alias in node.names]
                module_info.imports.append(f"from {module} import {', '.join(names)}")
            elif isinstance(node, ast.FunctionDef):
                func_info = self._parse_function(node)
                module_info.functions.append(func_info)
            elif isinstance(node, ast.AsyncFunctionDef):
                func_info = self._parse_function(node, is_async=True)
                module_info.functions.append(func_info)
            elif isinstance(node, ast.ClassDef):
                class_info = self._parse_class(node)
                module_info.classes.append(class_info)

        return module_info

    def _parse_function(
        self,
        node: ast.FunctionDef | ast.AsyncFunctionDef,
        is_method: bool = False,
        is_async: bool = False,
    ) -> FunctionInfo:
        """Parse a function definition node.

        Args:
            node: AST function definition node
            is_method: Whether this is a class method
            is_async: Whether this is an async function

        Returns:
            FunctionInfo with extracted information
        """
        # Get docstring
        docstring = ast.get_docstring(node) or ""

        # Parse parameters
        parameters = self._parse_parameters(node.args)

        # Get return annotation
        return_type = None
        if node.returns:
            return_type = ast.unparse(node.returns)

        # Build signature
        args_str = self._build_args_string(node.args)
        signature = f"{node.name}({args_str})"

        return FunctionInfo(
            name=node.name,
            signature=signature,
            docstring=docstring,
            parameters=parameters,
            return_type=return_type,
            is_method=is_method,
            is_async=is_async or isinstance(node, ast.AsyncFunctionDef),
        )

    def _parse_parameters(self, args: ast.arguments) -> list[ParameterInfo]:
        """Parse function parameters.

        Args:
            args: AST arguments node

        Returns:
            List of ParameterInfo objects
        """
        parameters = []

        # Process positional args
        for i, arg in enumerate(args.args):
            param = ParameterInfo(name=arg.arg)

            if arg.annotation:
                param.type_annotation = ast.unparse(arg.annotation)

            # Check for default value
            defaults_offset = len(args.args) - len(args.defaults)
            if i >= defaults_offset:
                default_idx = i - defaults_offset
                param.default_value = ast.unparse(args.defaults[default_idx])

            parameters.append(param)

        # Process *args
        if args.vararg:
            param = ParameterInfo(
                name=f"*{args.vararg.arg}",
                type_annotation=ast.unparse(args.vararg.annotation) if args.vararg.annotation else None,
            )
            parameters.append(param)

        # Process keyword-only args
        for i, arg in enumerate(args.kwonlyargs):
            param = ParameterInfo(name=arg.arg)

            if arg.annotation:
                param.type_annotation = ast.unparse(arg.annotation)

            if i < len(args.kw_defaults) and args.kw_defaults[i]:
                param.default_value = ast.unparse(args.kw_defaults[i])

            parameters.append(param)

        # Process **kwargs
        if args.kwarg:
            param = ParameterInfo(
                name=f"**{args.kwarg.arg}",
                type_annotation=ast.unparse(args.kwarg.annotation) if args.kwarg.annotation else None,
            )
            parameters.append(param)

        return parameters

    def _build_args_string(self, args: ast.arguments) -> str:
        """Build a string representation of function arguments.

        Args:
            args: AST arguments node

        Returns:
            String representation of arguments
        """
        parts = []

        # Regular args
        defaults_offset = len(args.args) - len(args.defaults)
        for i, arg in enumerate(args.args):
            arg_str = arg.arg
            if arg.annotation:
                arg_str += f": {ast.unparse(arg.annotation)}"
            if i >= defaults_offset:
                default_idx = i - defaults_offset
                arg_str += f" = {ast.unparse(args.defaults[default_idx])}"
            parts.append(arg_str)

        # *args
        if args.vararg:
            arg_str = f"*{args.vararg.arg}"
            if args.vararg.annotation:
                arg_str += f": {ast.unparse(args.vararg.annotation)}"
            parts.append(arg_str)

        # Keyword-only args
        for i, arg in enumerate(args.kwonlyargs):
            arg_str = arg.arg
            if arg.annotation:
                arg_str += f": {ast.unparse(arg.annotation)}"
            if i < len(args.kw_defaults) and args.kw_defaults[i]:
                arg_str += f" = {ast.unparse(args.kw_defaults[i])}"
            parts.append(arg_str)

        # **kwargs
        if args.kwarg:
            arg_str = f"**{args.kwarg.arg}"
            if args.kwarg.annotation:
                arg_str += f": {ast.unparse(args.kwarg.annotation)}"
            parts.append(arg_str)

        return ", ".join(parts)

    def _parse_class(self, node: ast.ClassDef) -> ClassInfo:
        """Parse a class definition node.

        Args:
            node: AST class definition node

        Returns:
            ClassInfo with extracted information
        """
        # Get docstring
        docstring = ast.get_docstring(node) or ""

        # Get base classes
        bases = [ast.unparse(base) for base in node.bases]

        # Parse methods and attributes
        methods = []
        attributes = []

        for item in node.body:
            if isinstance(item, (ast.FunctionDef, ast.AsyncFunctionDef)):
                method = self._parse_function(item, is_method=True)
                methods.append(method)
            elif isinstance(item, ast.AnnAssign) and isinstance(item.target, ast.Name):
                # Class attribute with type annotation
                attr = ParameterInfo(
                    name=item.target.id,
                    type_annotation=ast.unparse(item.annotation) if item.annotation else None,
                )
                attributes.append(attr)

        return ClassInfo(
            name=node.name,
            docstring=docstring,
            bases=bases,
            methods=methods,
            attributes=attributes,
        )


class DocumentBuilder:
    """Builds Word documents from Python code documentation.

    This class orchestrates the process of parsing Python source code
    and generating formatted Word documents with API documentation.

    Attributes:
        config: Generator configuration
        template_manager: Template manager for document styling
        formatter: Content formatter
        parser: Python code parser
        options: Generation options
    """

    def __init__(
        self,
        config: DocxGeneratorConfig | None = None,
        options: GenerationOptions | None = None,
    ) -> None:
        """Initialize the document builder.

        Args:
            config: Configuration object. If None, uses default.
            options: Generation options. If None, uses default.
        """
        self.config = config or DocxGeneratorConfig()
        self.options = options or GenerationOptions()
        self.template_manager = TemplateManager(self.config)
        self.formatter = ContentFormatter(self.config, self.options)
        self.parser = PythonCodeParser()

    def build_from_file(
        self,
        file_path: Path | str,
        output_path: Path | str | None = None,
    ) -> Document:
        """Build a Word document from a Python file.

        Args:
            file_path: Path to the Python file
            output_path: Optional path for saving the document

        Returns:
            The generated Document

        Raises:
            DocumentBuildError: If building fails
        """
        file_path = Path(file_path)

        try:
            validate_file_path(file_path, must_exist=True, must_be_file=True)
        except Exception as e:
            raise DocumentBuildError(f"Invalid file path: {e}") from e

        logger.info(f"Building document from {file_path}")

        try:
            # Parse the Python file
            module_info = self.parser.parse_file(file_path)

            # Build the document
            document = self._build_document(module_info)

            # Save if output path provided
            if output_path:
                self.save_document(document, output_path)

            return document

        except Exception as e:
            raise DocumentBuildError(
                f"Failed to build document from {file_path}: {e}",
                file_path=file_path,
            ) from e

    def build_from_source(
        self,
        source: str,
        module_name: str = "module",
        output_path: Path | str | None = None,
    ) -> Document:
        """Build a Word document from Python source code.

        Args:
            source: Python source code
            module_name: Name of the module
            output_path: Optional path for saving the document

        Returns:
            The generated Document
        """
        logger.info(f"Building document from source code")

        try:
            # Parse the source code
            module_info = self.parser.parse_source(source, module_name)

            # Build the document
            document = self._build_document(module_info)

            # Save if output path provided
            if output_path:
                self.save_document(document, output_path)

            return document

        except Exception as e:
            raise DocumentBuildError(
                f"Failed to build document from source: {e}",
            ) from e

    def build_from_directory(
        self,
        directory: Path | str,
        output_path: Path | str | None = None,
        recursive: bool = True,
    ) -> Document:
        """Build a Word document from all Python files in a directory.

        Args:
            directory: Path to the directory
            output_path: Optional path for saving the document
            recursive: Whether to process subdirectories

        Returns:
            The generated Document
        """
        directory = Path(directory)

        try:
            validate_file_path(directory, must_exist=True, must_be_dir=True)
        except Exception as e:
            raise DocumentBuildError(f"Invalid directory path: {e}") from e

        logger.info(f"Building document from directory {directory}")

        try:
            # Find all Python files
            if recursive:
                python_files = list(directory.rglob("*.py"))
            else:
                python_files = list(directory.glob("*.py"))

            # Exclude common patterns
            python_files = [
                f for f in python_files
                if not any(part.startswith(".") for part in f.parts)
                and "__pycache__" not in f.parts
                and not f.name.startswith("test_")
            ]

            if not python_files:
                raise DocumentBuildError(f"No Python files found in {directory}")

            # Create document
            document = self.template_manager.create_document()

            # Add cover page
            cover_data = CoverPageData(
                title=self.config.cover_title,
                subtitle=f"Generated from {directory.name}",
                author=self.config.cover_author,
            )
            self.template_manager.create_cover_page(document, cover_data)

            # Add table of contents
            self.template_manager.create_table_of_contents(document)

            # Process each file
            for file_path in sorted(python_files):
                try:
                    module_info = self.parser.parse_file(file_path)
                    self._add_module_to_document(document, module_info)
                except ParsingError as e:
                    logger.warning(f"Failed to parse {file_path}: {e}")
                    continue

            # Save if output path provided
            if output_path:
                self.save_document(document, output_path)

            return document

        except Exception as e:
            raise DocumentBuildError(
                f"Failed to build document from directory: {e}",
            ) from e

    def _build_document(self, module_info: ModuleInfo) -> Document:
        """Build a Word document from module information.

        Args:
            module_info: Module information to document

        Returns:
            The generated Document
        """
        # Create document with template
        document = self.template_manager.create_document()

        # Add cover page
        cover_data = CoverPageData(
            title=self.config.cover_title or module_info.name,
            subtitle=self.config.cover_subtitle,
            author=self.config.cover_author,
        )
        self.template_manager.create_cover_page(document, cover_data)

        # Add table of contents
        self.template_manager.create_table_of_contents(document)

        # Add module content
        self._add_module_to_document(document, module_info)

        return document

    def _add_module_to_document(
        self, document: Document, module_info: ModuleInfo
    ) -> None:
        """Add module documentation to the document.

        Args:
            document: The Word document
            module_info: Module information to add
        """
        # Add module heading
        self.formatter.add_heading(document, f"Module: {module_info.name}", level=1)

        # Add module docstring
        if module_info.docstring:
            self.formatter.add_paragraph(document, module_info.docstring)

        # Add imports section if enabled
        if self.options.include_imports and module_info.imports:
            self.formatter.add_heading(document, "Imports", level=2)
            self.formatter.add_bullet_list(document, module_info.imports)

        # Add functions section
        if module_info.functions:
            self.formatter.add_heading(document, "Functions", level=2)
            for func in module_info.functions:
                func.render(document, self.formatter)

        # Add classes section
        if module_info.classes:
            self.formatter.add_heading(document, "Classes", level=2)
            for cls in module_info.classes:
                cls.render(document, self.formatter)

    def save_document(
        self,
        document: Document,
        output_path: Path | str,
        overwrite: bool | None = None,
    ) -> Path:
        """Save a document to a file.

        Args:
            document: The Word document to save
            output_path: Path where to save the document
            overwrite: Whether to overwrite existing file. Uses config setting if None.

        Returns:
            Path to the saved file

        Raises:
            FileOperationError: If saving fails
        """
        output_path = Path(output_path)

        if overwrite is None:
            overwrite = self.config.overwrite_existing

        # Check for existing file
        if output_path.exists() and not overwrite:
            raise FileOperationError(
                f"File already exists: {output_path}",
                file_path=output_path,
                operation="save",
            )

        try:
            # Ensure output directory exists
            ensure_directory(output_path.parent)

            # Save document
            document.save(str(output_path))
            logger.info(f"Document saved to {output_path}")

            return output_path

        except Exception as e:
            raise FileOperationError(
                f"Failed to save document: {e}",
                file_path=output_path,
                operation="save",
            ) from e


class BatchDocumentBuilder:
    """Builds multiple Word documents in batch.

    This class provides functionality for generating documentation
    for multiple Python files or directories.
    """

    def __init__(
        self,
        config: DocxGeneratorConfig | None = None,
        options: GenerationOptions | None = None,
    ) -> None:
        """Initialize the batch document builder.

        Args:
            config: Configuration object. If None, uses default.
            options: Generation options. If None, uses default.
        """
        self.config = config or DocxGeneratorConfig()
        self.options = options or GenerationOptions()
        self.builder = DocumentBuilder(self.config, self.options)

    def build_batch(
        self,
        paths: list[Path | str],
        output_dir: Path | str,
        combine: bool = False,
    ) -> list[Path]:
        """Build documents for multiple files or directories.

        Args:
            paths: List of paths to process
            output_dir: Directory for output files
            combine: Whether to combine all into one document

        Returns:
            List of paths to generated documents
        """
        output_dir = Path(output_dir)
        ensure_directory(output_dir)

        output_paths = []

        if combine:
            # Build combined document
            output_path = output_dir / "combined_documentation.docx"
            document = self.builder.template_manager.create_document()

            # Add cover page
            cover_data = CoverPageData(
                title="Combined API Documentation",
                subtitle=f"Generated from {len(paths)} sources",
            )
            self.builder.template_manager.create_cover_page(document, cover_data)
            self.builder.template_manager.create_table_of_contents(document)

            for path in paths:
                path = Path(path)
                if path.is_file() and path.suffix == ".py":
                    try:
                        module_info = self.builder.parser.parse_file(path)
                        self.builder._add_module_to_document(document, module_info)
                    except ParsingError as e:
                        logger.warning(f"Failed to parse {path}: {e}")

            self.builder.save_document(document, output_path)
            output_paths.append(output_path)
        else:
            # Build individual documents
            for path in paths:
                path = Path(path)
                if path.is_file() and path.suffix == ".py":
                    output_path = output_dir / f"{path.stem}_documentation.docx"
                    try:
                        self.builder.build_from_file(path, output_path)
                        output_paths.append(output_path)
                    except DocumentBuildError as e:
                        logger.warning(f"Failed to build document for {path}: {e}")

        return output_paths
