import pdfplumber
import logging
from typing import Dict, List, Any
import re

logger = logging.getLogger(__name__)

class PDFProcessor:
    """Service for processing PDF files and extracting structured information"""
    
    def __init__(self):
        self.section_patterns = {
            'title': r'(?i)^(?:title|paper title)[:.\s]*(.+)$',
            'abstract': r'(?i)(?:^abstract|^\s*abstract)[:.\s]*',
            'introduction': r'(?i)(?:^1\.|^introduction|^\s*1\s+introduction)',
            'methodology': r'(?i)(?:^2\.|^method|^methodology|^\s*2\s+method)',
            'results': r'(?i)(?:^3\.|^results|^findings|^\s*3\s+results)',
            'discussion': r'(?i)(?:^4\.|^discussion|^\s*4\s+discussion)',
            'conclusion': r'(?i)(?:^5\.|^conclusion|^\s*5\s+conclusion)',
            'references': r'(?i)(?:^references|^bibliography|^\s*references)'
        }
    
    def extract_text(self, pdf_path: str) -> str:
        """Extract all text from PDF"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                full_text = ""
                for page_num, page in enumerate(pdf.pages, 1):
                    text = page.extract_text()
                    if text:
                        full_text += f"\n--- Page {page_num} ---\n" + text
                
                if not full_text.strip():
                    raise ValueError("No text could be extracted from the PDF")
                
                return full_text.strip()
                
        except Exception as e:
            logger.error(f"Error extracting text from PDF {pdf_path}: {str(e)}")
            raise
    
    def extract_structured_content(self, pdf_path: str) -> Dict[str, str]:
        """Extract structured content from research paper PDF"""
        try:
            full_text = self.extract_text(pdf_path)
            structured_content = self._parse_sections(full_text)
            
            # Add metadata
            structured_content['full_text'] = full_text
            structured_content['word_count'] = len(full_text.split())
            structured_content['char_count'] = len(full_text)
            
            return structured_content
            
        except Exception as e:
            logger.error(f"Error extracting structured content: {str(e)}")
            raise
    
    def _parse_sections(self, text: str) -> Dict[str, str]:
        """Parse text into different sections of a research paper"""
        sections = {}
        lines = text.split('\n')
        current_section = 'other'
        current_content = []
        
        for line in lines:
            line = line.strip()
            if not line:
                continue
            
            # Check if line matches any section pattern
            section_found = False
            for section_name, pattern in self.section_patterns.items():
                if re.match(pattern, line, re.IGNORECASE):
                    # Save previous section
                    if current_content:
                        sections[current_section] = '\n'.join(current_content).strip()
                    
                    # Start new section
                    current_section = section_name
                    current_content = []
                    
                    # For title, extract the title text
                    if section_name == 'title':
                        title_match = re.match(pattern, line, re.IGNORECASE)
                        if title_match and title_match.group(1):
                            current_content.append(title_match.group(1).strip())
                        else:
                            current_content.append(line)
                    else:
                        # Don't include the section header itself
                        pass
                    
                    section_found = True
                    break
            
            if not section_found:
                current_content.append(line)
        
        # Save the last section
        if current_content:
            sections[current_section] = '\n'.join(current_content).strip()
        
        return sections
    
    def extract_metadata(self, pdf_path: str) -> Dict[str, Any]:
        """Extract metadata from PDF"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                metadata = {
                    'total_pages': len(pdf.pages),
                    'pdf_metadata': pdf.metadata or {},
                }
                
                # Try to extract additional info from first page
                if pdf.pages:
                    first_page_text = pdf.pages[0].extract_text() or ""
                    metadata['first_page_preview'] = first_page_text[:500]
                
                return metadata
                
        except Exception as e:
            logger.error(f"Error extracting metadata: {str(e)}")
            return {}
    
    def validate_research_paper(self, text: str) -> Dict[str, bool]:
        """Validate if the PDF appears to be a research paper"""
        validation_results = {
            'has_abstract': bool(re.search(r'(?i)abstract', text)),
            'has_introduction': bool(re.search(r'(?i)introduction', text)),
            'has_references': bool(re.search(r'(?i)references|bibliography', text)),
            'has_methodology': bool(re.search(r'(?i)method|methodology', text)),
            'sufficient_length': len(text.split()) > 1000,  # At least 1000 words
            'has_academic_language': self._check_academic_language(text)
        }
        
        validation_results['is_research_paper'] = sum(validation_results.values()) >= 4
        
        return validation_results
    
    def _check_academic_language(self, text: str) -> bool:
        """Check for academic language patterns"""
        academic_indicators = [
            r'\b(?:hypothesis|methodology|analysis|findings|conclusion)\b',
            r'\b(?:significant|correlation|experimental|theoretical)\b',
            r'\b(?:research|study|investigation|examination)\b',
            r'\bet al\.',
            r'\bp\s*<\s*0\.05\b',
            r'\b(?:figure|table|equation)\s*\d+\b'
        ]
        
        text_lower = text.lower()
        matches = sum(1 for pattern in academic_indicators if re.search(pattern, text_lower))
        
        return matches >= 3  # At least 3 academic indicators