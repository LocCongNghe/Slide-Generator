import re
import json
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
import PyPDF2
import pdfplumber
from docx import Document
import markdown
from models import FileInfo


class FileProcessor:
    """Handle different file format processing"""
    
    @staticmethod
    def get_file_info(uploaded_file) -> FileInfo:
        """Extract file information"""
        extension = Path(uploaded_file.name).suffix.lower()
        return FileInfo(
            name=uploaded_file.name,
            size=uploaded_file.size,
            file_type=uploaded_file.type,
            extension=extension
        )
    
    @staticmethod
    def process_file(uploaded_file) -> str:
        """Process file based on its extension"""
        file_info = FileProcessor.get_file_info(uploaded_file)
        
        processors = {
            '.pdf': FileProcessor.process_pdf,
            '.docx': FileProcessor.process_docx,
            '.doc': FileProcessor.process_doc,
            '.md': FileProcessor.process_markdown,
            '.xmind': FileProcessor.process_xmind
        }
        
        processor = processors.get(file_info.extension)
        if processor:
            return processor(uploaded_file)
        else:
            return f"Error: Unsupported file format: {file_info.extension}"
    
    @staticmethod
    def process_pdf(uploaded_file) -> str:
        """Extract text from PDF file"""
        try:
            # Try with pdfplumber first (better for complex layouts)
            with pdfplumber.open(uploaded_file) as pdf:
                text = ""
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + "\n"
                if text.strip():
                    return text
        except Exception:
            pass
        
        try:
            # Fallback to PyPDF2
            pdf_reader = PyPDF2.PdfReader(uploaded_file)
            text = ""
            for page in pdf_reader.pages:
                text += page.extract_text() + "\n"
            return text
        except Exception as e:
            return f"Error reading PDF: {str(e)}"
    
    @staticmethod
    def process_docx(uploaded_file) -> str:
        """Extract text from DOCX file"""
        try:
            doc = Document(uploaded_file)
            text = ""
            for paragraph in doc.paragraphs:
                text += paragraph.text + "\n"
            return text
        except Exception as e:
            return f"Error reading DOCX: {str(e)}"
    
    @staticmethod
    def process_doc(uploaded_file) -> str:
        """Extract text from DOC file (legacy format)"""
        try:
            # For .doc files, we'll try to read as binary and extract what we can
            # Note: This is a simplified approach. For production, consider using python-docx2txt or antiword
            content = uploaded_file.read()
            # Try to decode and extract readable text
            try:
                text = content.decode('utf-8', errors='ignore')
            except:
                text = content.decode('latin-1', errors='ignore')
            
            # Clean up the text (remove control characters)
            cleaned_text = re.sub(r'[^\x20-\x7E\n\r\t]', ' ', text)
            # Remove excessive whitespace
            cleaned_text = re.sub(r'\s+', ' ', cleaned_text)
            
            return cleaned_text if cleaned_text.strip() else "Could not extract text from DOC file. Please convert to DOCX format for better results."
        except Exception as e:
            return f"Error reading DOC file: {str(e)}. Please convert to DOCX format."
    
    @staticmethod
    def process_markdown(uploaded_file) -> str:
        """Extract text from Markdown file"""
        try:
            content = uploaded_file.read().decode('utf-8')
            # Convert markdown to plain text (remove markdown syntax)
            html = markdown.markdown(content)
            # Simple HTML tag removal
            text = re.sub(r'<[^>]+>', '', html)
            return text
        except Exception as e:
            return f"Error reading Markdown: {str(e)}"
    
    @staticmethod
    def process_xmind(uploaded_file) -> str:
        """Extract text from XMind file"""
        try:
            # XMind files are ZIP archives containing XML
            with zipfile.ZipFile(uploaded_file, 'r') as zip_file:
                # Look for content.xml or content.json
                content_text = ""
                
                # Try to find and read content files
                for file_name in zip_file.namelist():
                    if 'content.xml' in file_name:
                        with zip_file.open(file_name) as xml_file:
                            try:
                                root = ET.parse(xml_file).getroot()
                                # Extract text from XML nodes
                                for elem in root.iter():
                                    if elem.text and elem.text.strip():
                                        content_text += elem.text.strip() + "\n"
                            except ET.ParseError:
                                continue
                    elif 'content.json' in file_name:
                        with zip_file.open(file_name) as json_file:
                            try:
                                data = json.loads(json_file.read().decode('utf-8'))
                                # Extract text from JSON structure
                                content_text += FileProcessor._extract_text_from_json(data)
                            except json.JSONDecodeError:
                                continue
                
                return content_text if content_text.strip() else "Could not extract meaningful content from XMind file."
                
        except Exception as e:
            return f"Error reading XMind file: {str(e)}"
    
    @staticmethod
    def _extract_text_from_json(data, text_content=""):
        """Recursively extract text from JSON structure"""
        if isinstance(data, dict):
            for key, value in data.items():
                if key in ['title', 'text', 'content', 'label', 'topic'] and isinstance(value, str):
                    text_content += value + "\n"
                elif isinstance(value, (dict, list)):
                    text_content = FileProcessor._extract_text_from_json(value, text_content)
        elif isinstance(data, list):
            for item in data:
                text_content = FileProcessor._extract_text_from_json(item, text_content)
        return text_content
