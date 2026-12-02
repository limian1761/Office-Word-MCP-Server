"""
Main entry point for the Word Document MCP Server.
"""

import mcp

from word_docx_tools.mcp_service.core import mcp_server


def run_server():
    """
    Runs the MCP server. This function is the entry point for the script
    defined in pyproject.toml.
    """
    # Import tools here to ensure they are registered with the mcp_server
    # but only when the server is actually run.
    import word_docx_tools.tools
    
    mcp_server.run(transport="stdio")


def run_http_server():
    """
    Runs the MCP server in HTTP (SSE) mode.
    """
    import word_docx_tools.tools
    
    mcp_server.run(transport="sse", host="0.0.0.0", port=8000)


if __name__ == "__main__":
    run_server()
