"""Exception classes for the docx_generator module.

This module defines custom exceptions used throughout the docx_generator
package for better error handling and debugging.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any


class DocxGeneratorError(Exception):
    """Base exception for all docx_generator errors.

    Attributes:
        message: Error message
        details: Additional error details
    """

    def __init__(self, message: str, details: dict[str, Any] | None = None) -> None:
        """Initialize the exception.

        Args:
            message: Error message
            details: Additional error details
        """
        super().__init__(message)
        self.message = message
        self.details = details or {}

    def __str__(self) -> str:
        """Return string representation of the error."""
        return self.message


class ConfigurationError(DocxGeneratorError):
    """Raised when there's an error in configuration.

    This includes invalid configuration values, missing required settings,
    or configuration file errors.
    """

    pass


class TemplateError(DocxGeneratorError):
    """Raised when there's an error with document templates.

    This includes missing template files, invalid template formats,
    or template loading errors.
    """

    def __init__(
        self,
        message: str,
        template_path: Path | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        """Initialize the exception.

        Args:
            message: Error message
            template_path: Path to the template file
            details: Additional error details
        """
        self.template_path = template_path
        all_details = details or {}
        if template_path:
            all_details["template_path"] = str(template_path)
        super().__init__(message, all_details)


class DocumentBuildError(DocxGeneratorError):
    """Raised when there's an error building the document.

    This includes errors during document assembly, content generation,
    or style application.
    """

    def __init__(
        self,
        message: str,
        file_path: Path | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        """Initialize the exception.

        Args:
            message: Error message
            file_path: Path to the source file being processed
            details: Additional error details
        """
        self.file_path = file_path
        all_details = details or {}
        if file_path:
            all_details["file_path"] = str(file_path)
        super().__init__(message, all_details)


class ParsingError(DocxGeneratorError):
    """Raised when there's an error parsing source code.

    This includes syntax errors, encoding issues, or AST parsing failures.
    """

    def __init__(
        self,
        message: str,
        file_path: Path | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        """Initialize the exception.

        Args:
            message: Error message
            file_path: Path to the source file
            details: Additional error details (may include 'line' and 'column')
        """
        self.file_path = file_path
        all_details = details or {}
        if file_path:
            all_details["file_path"] = str(file_path)
        super().__init__(message, all_details)


class FormattingError(DocxGeneratorError):
    """Raised when there's an error formatting content.

    This includes errors applying styles, formatting code blocks,
    or creating tables and lists.
    """

    pass


class ValidationError(DocxGeneratorError):
    """Raised when data validation fails.

    This includes invalid input data, schema validation failures,
    or constraint violations.
    """

    def __init__(
        self,
        message: str,
        field: str | None = None,
        value: Any = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        """Initialize the exception.

        Args:
            message: Error message
            field: Name of the field that failed validation
            value: The invalid value
            details: Additional error details
        """
        self.field = field
        self.value = value
        all_details = details or {}
        if field:
            all_details["field"] = field
        if value is not None:
            all_details["value"] = str(value)
        super().__init__(message, all_details)


class FileOperationError(DocxGeneratorError):
    """Raised when a file operation fails.

    This includes read/write errors, permission issues,
    or file not found errors.
    """

    def __init__(
        self,
        message: str,
        file_path: Path | None = None,
        operation: str | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        """Initialize the exception.

        Args:
            message: Error message
            file_path: Path to the file
            operation: The operation being performed (read, write, etc.)
            details: Additional error details
        """
        self.file_path = file_path
        self.operation = operation
        all_details = details or {}
        if file_path:
            all_details["file_path"] = str(file_path)
        if operation:
            all_details["operation"] = operation
        super().__init__(message, all_details)


class NotInitializedError(DocxGeneratorError):
    """Raised when an operation is attempted on an uninitialized object.

    This is used when a method is called before the required setup
    or initialization has been performed.
    """

    pass
