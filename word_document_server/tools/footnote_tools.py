"""
Footnote and endnote tools for Word Document Server.

Footnotes are stored in word/footnotes.xml and referenced from document.xml
via w:footnoteReference; endnotes use word/endnotes.xml and
w:endnoteReference. The tools below manipulate those OOXML parts directly.
"""
import os
from typing import Optional, Dict, Any

from docx import Document

from word_document_server.utils.file_utils import (
    check_file_writeable, ensure_docx_extension, get_file_lock,
)
from word_document_server.core.footnotes import (
    add_footnote_robust,
    add_endnote_robust,
    delete_footnote_robust,
    delete_endnote_robust,
    validate_document_footnotes,
    validate_document_endnotes,
    convert_footnotes_to_endnotes_file,
    apply_footnote_style_customization,
)


def _validate_paragraph_index(paragraph_index) -> (Optional[int], Optional[str]):
    try:
        return int(paragraph_index), None
    except (ValueError, TypeError):
        return None, "Invalid parameter: paragraph_index must be an integer"


async def add_footnote_to_document(filename: str, paragraph_index: int, footnote_text: str) -> str:
    """Add a real Word footnote at the end of a paragraph.

    Args:
        filename: Path to the Word document
        paragraph_index: Index of the paragraph to add the footnote to (0-based)
        footnote_text: Text content of the footnote
    """
    filename = ensure_docx_extension(filename)
    paragraph_index, error = _validate_paragraph_index(paragraph_index)
    if error:
        return error
    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            _success, message, _details = add_footnote_robust(
                filename=filename,
                paragraph_index=paragraph_index,
                footnote_text=footnote_text,
                position="after",
                validate_location=True,
            )
        return message
    except Exception as e:
        return f"Failed to add footnote: {str(e)}"


async def add_endnote_to_document(filename: str, paragraph_index: int, endnote_text: str,
                                  output_filename: Optional[str] = None) -> str:
    """Add a real Word endnote at the end of a paragraph."""
    filename = ensure_docx_extension(filename)
    paragraph_index, error = _validate_paragraph_index(paragraph_index)
    if error:
        return error
    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            _success, message, _details = add_endnote_robust(
                filename=filename,
                paragraph_index=paragraph_index,
                endnote_text=endnote_text,
                output_filename=output_filename,
                position="after",
                validate_location=True,
            )
        return message
    except Exception as e:
        return f"Failed to add endnote: {str(e)}"


async def convert_footnotes_to_endnotes_in_document(filename: str) -> str:
    """Convert all real footnotes in a Word document to endnotes."""
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            _success, message, _count = convert_footnotes_to_endnotes_file(filename)
        return message
    except Exception as e:
        return f"Failed to convert footnotes to endnotes: {str(e)}"


async def add_footnote_after_text(filename: str, search_text: str, footnote_text: str,
                                  output_filename: Optional[str] = None) -> str:
    """Add a real footnote immediately after specific text in a Word document."""
    filename = ensure_docx_extension(filename)
    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            _success, message, _details = add_footnote_robust(
                filename=filename,
                search_text=search_text,
                footnote_text=footnote_text,
                output_filename=output_filename,
                position="after",
                validate_location=True,
            )
        return message
    except Exception as e:
        return f"Failed to add footnote: {str(e)}"


async def add_footnote_before_text(filename: str, search_text: str, footnote_text: str,
                                   output_filename: Optional[str] = None) -> str:
    """Add a real footnote immediately before specific text in a Word document."""
    filename = ensure_docx_extension(filename)
    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            _success, message, _details = add_footnote_robust(
                filename=filename,
                search_text=search_text,
                footnote_text=footnote_text,
                output_filename=output_filename,
                position="before",
                validate_location=True,
            )
        return message
    except Exception as e:
        return f"Failed to add footnote: {str(e)}"


async def add_footnote_enhanced(filename: str, paragraph_index: int, footnote_text: str,
                                output_filename: Optional[str] = None) -> str:
    """Add a real footnote at the end of a paragraph, optionally to a copy."""
    filename = ensure_docx_extension(filename)
    paragraph_index, error = _validate_paragraph_index(paragraph_index)
    if error:
        return error
    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            _success, message, _details = add_footnote_robust(
                filename=filename,
                paragraph_index=paragraph_index,
                footnote_text=footnote_text,
                output_filename=output_filename,
                position="after",
                validate_location=True,
            )
        return message
    except Exception as e:
        return f"Failed to add footnote: {str(e)}"


async def customize_footnote_style(filename: str, numbering_format: str = "1, 2, 3",
                                   start_number: int = 1, font_name: Optional[str] = None,
                                   font_size: Optional[int] = None) -> str:
    """Customize real footnote numbering and font formatting.

    Writes w:footnotePr (numFmt/numStart) into settings.xml and each section's
    sectPr, and updates the FootnoteText style for font_name/font_size.
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            doc = Document(filename)
            count = apply_footnote_style_customization(
                doc, numbering_format=numbering_format,
                start_number=start_number, font_name=font_name,
                font_size=font_size,
            )
            doc.save(filename)
        return (
            f"Footnote style and numbering customized in {filename} "
            f"({count} footnote reference(s) affected)"
        )
    except ValueError as e:
        return f"Failed to customize footnote style: {e}"
    except Exception as e:
        return f"Failed to customize footnote style: {str(e)}"


async def delete_footnote_from_document(filename: str, footnote_id: Optional[int] = None,
                                        search_text: Optional[str] = None,
                                        output_filename: Optional[str] = None) -> str:
    """Delete a real footnote by ID or by text next to its reference."""
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            _success, message, _details = delete_footnote_robust(
                filename=filename,
                footnote_id=footnote_id,
                search_text=search_text,
                output_filename=output_filename,
                clean_orphans=True,
            )
        return message
    except Exception as e:
        return f"Failed to delete footnote: {str(e)}"


# ============================================================================
# Robust tool functions with Dict returns for structured responses
# ============================================================================

async def add_footnote_robust_tool(
    filename: str,
    search_text: Optional[str] = None,
    paragraph_index: Optional[int] = None,
    footnote_text: str = "",
    validate_location: bool = True,
    auto_repair: bool = False,
    output_filename: Optional[str] = None,
) -> Dict[str, Any]:
    """Add a real footnote with structured validation and error handling."""
    filename = ensure_docx_extension(filename)
    if paragraph_index is not None:
        paragraph_index, error = _validate_paragraph_index(paragraph_index)
        if error:
            return {"success": False, "message": error, "details": None}

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return {
            "success": False,
            "message": f"Cannot modify document: {error_message}",
            "details": None,
        }

    try:
        async with get_file_lock(filename):
            success, message, details = add_footnote_robust(
                filename=filename,
                search_text=search_text,
                paragraph_index=paragraph_index,
                footnote_text=footnote_text,
                output_filename=output_filename,
                validate_location=validate_location,
                auto_repair=auto_repair,
            )
        return {"success": success, "message": message, "details": details}
    except Exception as e:
        return {
            "success": False,
            "message": f"Failed to add footnote: {str(e)}",
            "details": None,
        }


async def delete_footnote_robust_tool(
    filename: str,
    footnote_id: Optional[int] = None,
    search_text: Optional[str] = None,
    clean_orphans: bool = True,
    output_filename: Optional[str] = None,
) -> Dict[str, Any]:
    """Delete a real footnote with optional orphan cleanup."""
    filename = ensure_docx_extension(filename)
    if footnote_id is not None:
        try:
            footnote_id = int(footnote_id)
        except (ValueError, TypeError):
            return {
                "success": False,
                "message": "Invalid parameter: footnote_id must be an integer",
                "details": None,
            }

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return {
            "success": False,
            "message": f"Cannot modify document: {error_message}",
            "details": None,
        }

    try:
        async with get_file_lock(filename):
            success, message, details = delete_footnote_robust(
                filename=filename,
                footnote_id=footnote_id,
                search_text=search_text,
                output_filename=output_filename,
                clean_orphans=clean_orphans,
            )
        return {"success": success, "message": message, "details": details}
    except Exception as e:
        return {
            "success": False,
            "message": f"Failed to delete footnote: {str(e)}",
            "details": None,
        }


async def add_endnote_robust_tool(
    filename: str,
    search_text: Optional[str] = None,
    paragraph_index: Optional[int] = None,
    endnote_text: str = "",
    validate_location: bool = True,
    auto_repair: bool = False,
    output_filename: Optional[str] = None,
) -> Dict[str, Any]:
    """Add a real endnote with structured validation and error handling."""
    filename = ensure_docx_extension(filename)
    if paragraph_index is not None:
        paragraph_index, error = _validate_paragraph_index(paragraph_index)
        if error:
            return {"success": False, "message": error, "details": None}

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return {
            "success": False,
            "message": f"Cannot modify document: {error_message}",
            "details": None,
        }

    try:
        async with get_file_lock(filename):
            success, message, details = add_endnote_robust(
                filename=filename,
                search_text=search_text,
                paragraph_index=paragraph_index,
                endnote_text=endnote_text,
                output_filename=output_filename,
                validate_location=validate_location,
                auto_repair=auto_repair,
            )
        return {"success": success, "message": message, "details": details}
    except Exception as e:
        return {
            "success": False,
            "message": f"Failed to add endnote: {str(e)}",
            "details": None,
        }


async def delete_endnote_robust_tool(
    filename: str,
    endnote_id: Optional[int] = None,
    search_text: Optional[str] = None,
    clean_orphans: bool = True,
    output_filename: Optional[str] = None,
) -> Dict[str, Any]:
    """Delete a real endnote with optional orphan cleanup."""
    filename = ensure_docx_extension(filename)
    if endnote_id is not None:
        try:
            endnote_id = int(endnote_id)
        except (ValueError, TypeError):
            return {
                "success": False,
                "message": "Invalid parameter: endnote_id must be an integer",
                "details": None,
            }

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return {
            "success": False,
            "message": f"Cannot modify document: {error_message}",
            "details": None,
        }

    try:
        async with get_file_lock(filename):
            success, message, details = delete_endnote_robust(
                filename=filename,
                endnote_id=endnote_id,
                search_text=search_text,
                output_filename=output_filename,
                clean_orphans=clean_orphans,
            )
        return {"success": success, "message": message, "details": details}
    except Exception as e:
        return {
            "success": False,
            "message": f"Failed to delete endnote: {str(e)}",
            "details": None,
        }


async def delete_endnote_from_document(filename: str, endnote_id: Optional[int] = None,
                                        search_text: Optional[str] = None,
                                        output_filename: Optional[str] = None) -> str:
    """Delete a real endnote by ID or by text next to its reference."""
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}. Consider creating a copy first."

    try:
        async with get_file_lock(filename):
            _success, message, _details = delete_endnote_robust(
                filename=filename,
                endnote_id=endnote_id,
                search_text=search_text,
                output_filename=output_filename,
                clean_orphans=True,
            )
        return message
    except Exception as e:
        return f"Failed to delete endnote: {str(e)}"


async def validate_footnotes_tool(filename: str) -> Dict[str, Any]:
    """Validate real footnotes in a document and return a structured report."""
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return {
            "valid": False,
            "message": f"Document {filename} does not exist",
            "report": {},
        }

    is_valid, message, report = validate_document_footnotes(filename)
    return {"valid": is_valid, "message": message, "report": report}


async def validate_endnotes_tool(filename: str) -> Dict[str, Any]:
    """Validate real endnotes in a document and return a structured report."""
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return {
            "valid": False,
            "message": f"Document {filename} does not exist",
            "report": {},
        }

    is_valid, message, report = validate_document_endnotes(filename)
    return {"valid": is_valid, "message": message, "report": report}


# ============================================================================
# Compatibility wrappers for robust tools (maintain backward compatibility)
# ============================================================================

async def add_footnote_to_document_robust(
    filename: str,
    paragraph_index: int,
    footnote_text: str
) -> str:
    """Robust version of add_footnote_to_document (string return)."""
    result = await add_footnote_robust_tool(
        filename=filename,
        paragraph_index=paragraph_index,
        footnote_text=footnote_text,
    )
    return result["message"]


async def add_footnote_after_text_robust(
    filename: str,
    search_text: str,
    footnote_text: str,
    output_filename: Optional[str] = None
) -> str:
    """Robust version of add_footnote_after_text (string return)."""
    filename = ensure_docx_extension(filename)
    if not os.path.exists(filename):
        return f"Document {filename} does not exist"
    try:
        async with get_file_lock(filename):
            _success, message, _details = add_footnote_robust(
                filename=filename, search_text=search_text,
                footnote_text=footnote_text, output_filename=output_filename,
                position="after", validate_location=True,
            )
        return message
    except Exception as e:
        return f"Failed to add footnote: {str(e)}"


async def add_footnote_before_text_robust(
    filename: str,
    search_text: str,
    footnote_text: str,
    output_filename: Optional[str] = None
) -> str:
    """Robust version of add_footnote_before_text (string return)."""
    filename = ensure_docx_extension(filename)
    if not os.path.exists(filename):
        return f"Document {filename} does not exist"
    try:
        async with get_file_lock(filename):
            _success, message, _details = add_footnote_robust(
                filename=filename, search_text=search_text,
                footnote_text=footnote_text, output_filename=output_filename,
                position="before", validate_location=True,
            )
        return message
    except Exception as e:
        return f"Failed to add footnote: {str(e)}"


async def delete_footnote_from_document_robust(
    filename: str,
    footnote_id: Optional[int] = None,
    search_text: Optional[str] = None,
    output_filename: Optional[str] = None
) -> str:
    """Robust version of delete_footnote_from_document (string return)."""
    filename = ensure_docx_extension(filename)
    if not os.path.exists(filename):
        return f"Document {filename} does not exist"
    try:
        async with get_file_lock(filename):
            _success, message, _details = delete_footnote_robust(
                filename=filename, footnote_id=footnote_id,
                search_text=search_text, output_filename=output_filename,
                clean_orphans=True,
            )
        return message
    except Exception as e:
        return f"Failed to delete footnote: {str(e)}"
