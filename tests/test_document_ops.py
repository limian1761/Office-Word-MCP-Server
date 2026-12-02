"""
Tests for document operations.
"""
import pytest
from unittest.mock import patch, MagicMock

from word_docx_tools.operations import document_ops


def test_create_document():


    """Test document creation."""


    mock_word_app = MagicMock()


    mock_doc = MagicMock()


    mock_word_app.Documents.Add.return_value = mock_doc


    


    with patch('word_docx_tools.mcp_service.app_context.AppContext.get_instance') as mock_get_instance:


        mock_ctx = MagicMock()


        mock_get_instance.return_value = mock_ctx


        result = document_ops.create_document(mock_word_app)


        


    assert result == mock_doc


    mock_word_app.Documents.Add.assert_called_once()








def test_open_document():


    """Test document opening."""


    mock_word_app = MagicMock()


    mock_doc = MagicMock()


    mock_word_app.Documents.Open.return_value = mock_doc


    file_path = "test.docx"


    


    with patch('os.path.exists', return_value=True):


        with patch('word_docx_tools.mcp_service.app_context.AppContext.get_instance') as mock_get_instance:


            mock_ctx = MagicMock()


            mock_get_instance.return_value = mock_ctx


            result = document_ops.open_document(mock_word_app, file_path)


        


    assert result == mock_doc


    mock_word_app.Documents.Open.assert_called_once_with(file_path)








def test_save_document():


    """Test document saving."""


    mock_doc = MagicMock()


    mock_doc.FullName = "C:\\test.docx"


    


    result = document_ops.save_document(mock_doc)


    assert result == "C:\\test.docx"


    mock_doc.Save.assert_called_once()








def test_save_document_as():


    """Test document saving as."""


    mock_doc = MagicMock()


    file_path = "new_test.docx"


    


    with patch('os.path.normpath', return_value=file_path):


        with patch('os.path.dirname', return_value=""):


            result = document_ops.save_document(mock_doc, file_path)


    


    assert result == file_path


    # Word 2010+ uses SaveAs2


    mock_doc.SaveAs2.assert_called_once_with(FileName=file_path)








def test_close_document():


    """Test document closing."""


    mock_doc = MagicMock()


    


    result = document_ops.close_document(mock_doc, save_changes=False)


    assert result is True


    mock_doc.Close.assert_called_once_with(SaveChanges=False)

