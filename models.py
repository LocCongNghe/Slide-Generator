from dataclasses import dataclass
from typing import List, Optional, Dict, Any

@dataclass
class SlideContent:
    title: str
    content: List[str]
    slide_type: str
    visual_description: str = ""
    
    # Additional properties for advanced slide types
    chart_data: Optional[Dict[str, Any]] = None
    table_data: Optional[Dict[str, Any]] = None
    comparison_data: Optional[Dict[str, Any]] = None
    image_path: Optional[str] = None
    caption: Optional[str] = None
    description: Optional[str] = None
    is_blank: bool = False
    
    def __post_init__(self):
        """Validate and clean slide content after initialization"""
        if not isinstance(self.content, list):
            self.content = [str(self.content)] if self.content else []
        
        # Remove empty or None content items
        self.content = [item for item in self.content if item and str(item).strip()]

@dataclass
class PresentationConfig:
    """Enhanced configuration for presentation generation"""
    slide_count: Optional[int] = None
    language: str = "English"
    temperature: float = 0.7
    max_tokens: int = 3072
    model: str = "misa-qwen3-235b"
    
    
    enable_charts: bool = True
    enable_tables: bool = True
    enable_images: bool = False  
    enable_comparisons: bool = True
    auto_generate_visuals: bool = False  

@dataclass
class FileInfo:
    """Information about uploaded files"""
    name: str
    size: int
    file_type: str
    extension: str

