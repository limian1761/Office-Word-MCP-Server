# Office Word MCP Server

## Project Overview

This project implements a **Model Context Protocol (MCP) Server** for **Microsoft Word**. It enables AI agents to programmatically interact with Word documents using the local COM automation interface.

**Key Features:**
*   **Direct COM Integration:** Uses `pywin32` for full fidelity access to Office objects (Tables, Images, Styles, etc.).
*   **Context Management:** Maintains an `AppContext` (Active Document, Active Context, Active Object) to simplify tool calls, replacing complex "Locators".
*   **Comprehensive Operations:** Support for creating documents, text manipulation, tables, images, comments, and styling.
*   **MCP Compliant:** Built on the standard Python MCP SDK.

## Architecture

The system follows a layered architecture to decouple protocol handling from Word automation:

1.  **MCP Service Layer (`word_docx_tools/mcp_service/`)**: Defines tools and routes requests.
2.  **App Context (`word_docx_tools/contexts/`)**: Manages state (which document is open, what is selected).
3.  **Operations Layer (`word_docx_tools/operations/`)**: Business logic for specific entities (e.g., `table_ops.py`, `text_operations.py`).
4.  **COM Backend (`word_docx_tools/com_backend/`)**: Direct interaction with the `win32com.client` Word application object.

## Development & Usage

### Prerequisites
*   Windows 10/11
*   Microsoft Word (2016+)
*   Python 3.11+

### Installation
Dependencies are managed via `pyproject.toml`.

```bash
# Install dependencies (using pip)
pip install -e .

# OR using uv (recommended in config)
uv sync
```

### Running the Server

**Standard Mode (Stdio):**
```bash
python -m word_docx_tools
# OR via the installed script
word_docx_tools
```

**HTTP Mode (for debugging):**
```bash
word_docx_tools_http
```

### Testing
Tests are located in `tests/` and use `pytest`.

```bash
# Run all tests
pytest

# Run specific test file
pytest tests/test_text_operations.py
```

## Key Files & Directories

*   **`word_docx_tools/main.py`**: Entry point for the server.
*   **`mcp-config.json`**: Configuration for MCP clients (e.g., Claude Desktop).
*   **`word_docx_tools/mcp_service/app_context.py`**: Core state management logic.
*   **`word_docx_tools/com_backend/word_backend.py`**: Wrapper around the Word COM object.
*   **`docs/Architecture.md`**: Detailed architectural documentation.

## Coding Conventions
*   **Type Hinting:** Extensive use of Python type hints.
*   **Error Handling:** Custom exception hierarchy in `word_docx_tools/common/exceptions.py`.
*   **Style:** Follows `black` and `isort` formatting.
*   **Philosophy:** "Ockham's Razor" - Keep interfaces simple and context-aware.
