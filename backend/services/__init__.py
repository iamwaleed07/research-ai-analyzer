"""
Services package for research paper scoring API.

This package contains all the core services for processing research papers:
- PDF processing and text extraction
- Embedding creation and FAISS storage
- AI-powered scoring using Gemini
- Excel report generation
"""

from .pdf_processor import PDFProcessor
from .embedding_service import EmbeddingService
from .scoring_service import ScoringService
from .excel_service import ExcelService

__all__ = [
    'PDFProcessor',
    'EmbeddingService', 
    'ScoringService',
    'ExcelService'
]

__version__ = '1.0.0'