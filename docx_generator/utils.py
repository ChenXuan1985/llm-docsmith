"""Utility functions for the docx_generator module.

This module provides common utility functions used across the docx_generator
package for tasks like text processing, file handling, and validation.
"""

from __future__ import annotations

import re
import hashlib
from pathlib import Path
from typing import Any, TypeVar

from .errors import ValidationError, FileOperationError

T = TypeVar("T")


def validate_rgb_color(color: str) -> str:
    """Validate and normalize an RGB color string.

    Args:
        color: Color string in hex format (e.g., '#FF0000' or 'FF0000')

    Returns:
        Normalized uppercase color string without '#'

    Raises:
        ValidationError: If the color format is invalid
    """
    color = color.lstrip("#").upper()
    # Allow 3-character shorthand (e.g., "ABC" -> "AABBCC")
    if len(color) == 3:
        color = "".join(c * 2 for c in color)
    if len(color) != 6:
        raise ValidationError(
            f"Color must be 6 characters, got {len(color)}",
            field="color",
            value=color,
        )
    if not all(c in "0123456789ABCDEF" for c in color):
        raise ValidationError(
            "Color must contain only hex digits (0-9, A-F)",
            field="color",
            value=color,
        )
    return color


def validate_file_path(
    path: Path | str,
    must_exist: bool = False,
    must_be_file: bool = False,
    must_be_dir: bool = False,
    extensions: list[str] | None = None,
) -> Path:
    """Validate a file path.

    Args:
        path: Path to validate
        must_exist: Whether the path must exist
        must_be_file: Whether the path must be a file
        must_be_dir: Whether the path must be a directory
        extensions: List of allowed file extensions (e.g., ['.py', '.docx'])

    Returns:
        Validated Path object

    Raises:
        ValidationError: If validation fails
        FileOperationError: If file operation fails
    """
    path = Path(path)

    if must_exist and not path.exists():
        raise FileOperationError(
            f"Path does not exist: {path}",
            file_path=path,
            operation="validate",
        )

    if must_be_file and path.exists() and not path.is_file():
        raise ValidationError(
            f"Path must be a file: {path}",
            field="path",
            value=str(path),
        )

    if must_be_dir and path.exists() and not path.is_dir():
        raise ValidationError(
            f"Path must be a directory: {path}",
            field="path",
            value=str(path),
        )

    if extensions and path.suffix.lower() not in [ext.lower() for ext in extensions]:
        raise ValidationError(
            f"File must have one of these extensions: {extensions}",
            field="path",
            value=str(path),
        )

    return path


def ensure_directory(path: Path | str, create: bool = True) -> Path:
    """Ensure a directory exists.

    Args:
        path: Directory path
        create: Whether to create the directory if it doesn't exist

    Returns:
        Path object for the directory

    Raises:
        FileOperationError: If directory cannot be created
    """
    path = Path(path)

    if path.exists():
        if not path.is_dir():
            raise FileOperationError(
                f"Path exists but is not a directory: {path}",
                file_path=path,
                operation="ensure_directory",
            )
        return path

    if create:
        try:
            path.mkdir(parents=True, exist_ok=True)
        except OSError as e:
            raise FileOperationError(
                f"Failed to create directory: {e}",
                file_path=path,
                operation="mkdir",
            ) from e

    return path


def safe_read_file(path: Path | str, encoding: str = "utf-8") -> str:
    """Safely read a text file.

    Args:
        path: File path
        encoding: File encoding

    Returns:
        File contents as string

    Raises:
        FileOperationError: If file cannot be read
    """
    path = Path(path)

    if not path.exists():
        raise FileOperationError(
            f"File not found: {path}",
            file_path=path,
            operation="read",
        )

    if not path.is_file():
        raise FileOperationError(
            f"Path is not a file: {path}",
            file_path=path,
            operation="read",
        )

    try:
        return path.read_text(encoding=encoding)
    except UnicodeDecodeError as e:
        raise FileOperationError(
            f"Failed to decode file with {encoding} encoding: {e}",
            file_path=path,
            operation="read",
        ) from e
    except OSError as e:
        raise FileOperationError(
            f"Failed to read file: {e}",
            file_path=path,
            operation="read",
        ) from e


def safe_write_file(
    path: Path | str,
    content: str,
    encoding: str = "utf-8",
    overwrite: bool = False,
) -> Path:
    """Safely write a text file.

    Args:
        path: File path
        content: Content to write
        encoding: File encoding
        overwrite: Whether to overwrite existing file

    Returns:
        Path to the written file

    Raises:
        FileOperationError: If file cannot be written
    """
    path = Path(path)

    if path.exists() and not overwrite:
        raise FileOperationError(
            f"File already exists (use overwrite=True to replace): {path}",
            file_path=path,
            operation="write",
        )

    # Ensure parent directory exists
    ensure_directory(path.parent)

    try:
        path.write_text(content, encoding=encoding)
        return path
    except OSError as e:
        raise FileOperationError(
            f"Failed to write file: {e}",
            file_path=path,
            operation="write",
        ) from e


def truncate_text(text: str, max_length: int, suffix: str = "...") -> str:
    """Truncate text to a maximum length.

    Args:
        text: Text to truncate
        max_length: Maximum length
        suffix: Suffix to add if truncated

    Returns:
        Truncated text
    """
    if len(text) <= max_length:
        return text
    return text[: max_length - len(suffix)] + suffix


# Alias for backward compatibility
truncate_string = truncate_text


def wrap_text_lines(text: str, max_width: int, indent: str = "") -> list[str]:
    """Wrap text into lines of maximum width.

    Args:
        text: Text to wrap
        max_width: Maximum line width
        indent: Indentation for continuation lines

    Returns:
        List of wrapped lines
    """
    words = text.split()
    if not words:
        return []

    lines = []
    current_line = words[0]

    for word in words[1:]:
        if len(current_line) + 1 + len(word) <= max_width:
            current_line += " " + word
        else:
            lines.append(current_line)
            current_line = indent + word

    lines.append(current_line)
    return lines


def sanitize_filename(filename: str, replacement: str = "_") -> str:
    """Sanitize a filename by removing or replacing invalid characters.

    Args:
        filename: Original filename
        replacement: Replacement character for invalid characters

    Returns:
        Sanitized filename
    """
    # Characters not allowed in Windows filenames
    invalid_chars = '<>:"/\\|?*'

    for char in invalid_chars:
        filename = filename.replace(char, replacement)

    # Remove leading/trailing spaces and dots
    filename = filename.strip(" .")

    # Ensure filename is not empty
    if not filename:
        filename = "unnamed"

    return filename


def compute_file_hash(path: Path | str, algorithm: str = "md5") -> str:
    """Compute the hash of a file.

    Args:
        path: File path
        algorithm: Hash algorithm (md5, sha1, sha256)

    Returns:
        Hex digest of the file hash

    Raises:
        FileOperationError: If file cannot be read
        ValueError: If algorithm is not supported
    """
    path = Path(path)

    if not path.exists():
        raise FileOperationError(
            f"File not found: {path}",
            file_path=path,
            operation="hash",
        )

    hash_func = getattr(hashlib, algorithm, None)
    if hash_func is None:
        raise ValueError(f"Unsupported hash algorithm: {algorithm}")

    try:
        with open(path, "rb") as f:
            return hash_func(f.read()).hexdigest()
    except OSError as e:
        raise FileOperationError(
            f"Failed to read file for hashing: {e}",
            file_path=path,
            operation="hash",
        ) from e


def merge_dicts(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    """Merge two dictionaries, with override taking precedence.

    Args:
        base: Base dictionary
        override: Dictionary with override values

    Returns:
        Merged dictionary
    """
    result = base.copy()
    result.update(override)
    return result


def get_nested_value(data: dict[str, Any], path: str, default: T | None = None) -> T | None:
    """Get a nested value from a dictionary using dot notation.

    Args:
        data: Dictionary to search
        path: Dot-separated path (e.g., 'style.font.size')
        default: Default value if path not found

    Returns:
        Value at the path or default
    """
    keys = path.split(".")
    current: Any = data

    for key in keys:
        if isinstance(current, dict) and key in current:
            current = current[key]
        else:
            return default

    return current


def is_python_file(path: Path | str) -> bool:
    """Check if a file is a Python file.

    Args:
        path: File path

    Returns:
        True if the file has a .py extension
    """
    return Path(path).suffix.lower() == ".py"


def extract_module_name(path: Path | str) -> str:
    """Extract the module name from a file path.

    Args:
        path: File path

    Returns:
        Module name (filename without extension)
    """
    return Path(path).stem


def format_file_size(size_bytes: int) -> str:
    """Format file size in human-readable format.

    Args:
        size_bytes: Size in bytes

    Returns:
        Formatted size string (e.g., "1.5 MB")
    """
    for unit in ["B", "KB", "MB", "GB"]:
        if size_bytes < 1024:
            return f"{size_bytes:.1f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.1f} TB"
