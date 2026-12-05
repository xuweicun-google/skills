"""An Agent/backend can register these ordinary Python functions as tools.

No framework dependency, network request, or model invocation. The host must
authorize local paths and retain source_sha256 from its most recent check.
"""

from tender_docx import check_docx, modify_docx, generate_docx


def check_tender(document_path: str, requirements: dict) -> dict:
    return check_docx(document_path, requirements)


def modify_tender(document_path: str, requirements: dict, new_output_directory: str,
                  source_sha256: str, edits: dict | None = None) -> dict:
    return modify_docx(document_path, requirements, new_output_directory,
                       expected_sha256=source_sha256, edits=edits)


def generate_tender(technical_path: str, solicitation_path: str,
                    new_output_directory: str, config: dict | None = None) -> dict:
    return generate_docx(technical_path, solicitation_path, new_output_directory,
                         config=config)
