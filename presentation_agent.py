import json
import pandas as pd
from typing import List, Optional, Generator, Dict, Any
from openai import OpenAI

from models import SlideContent, PresentationConfig
from config import API_CONFIG


class PresentationAgent:
    """AI agent for generating presentations with streaming support and advanced slide types"""
    
    def __init__(self, base_url: str = None, api_key: str = None, app_code: str = None):
        """Initialize the AI Presentation Generator Agent"""
        self.client = OpenAI(
            base_url=base_url or API_CONFIG["base_url"],
            api_key=api_key or API_CONFIG["api_key"],
            default_headers={
                "App-Code": app_code or API_CONFIG["app_code"]
            }
        )

        self.streaming_system_prompt = """
You are an expert presentation creator AI agent with advanced capabilities. Your task is to transform any input text into a well-structured, engaging presentation using various slide types and formats.

---

### OUTPUT FORMAT FOR STREAMING

Generate each slide as a complete JSON object on a new line like this:
```json
{"slide_number": 1, "slide_type": "title", "title": "Introduction", "content": ["Subtitle or description"], "visual_description": "A modern header slide with company logo"}
{"slide_number": 2, "slide_type": "content", "title": "Overview", "content": ["Key concept 1", "Key concept 2", "Key concept 3"], "visual_description": "Infographic showing the main components"}
```

**DO NOT** wrap slides in a `presentation` object.  
**Each line must be a valid, complete JSON object.**

---

## AVAILABLE SLIDE TYPES

### 1. **TITLE SLIDE**
- `slide_type`: `"title"`
- **Use for**: Opening slide, section introductions
- **Structure**:
```json
{"slide_type": "title", "title": "Main Title", "content": ["Subtitle or tagline"]}
```

---

### 2. **CONTENT / BULLET POINTS SLIDE**
- `slide_type`: `"content"` or `"bullet_points"`
- **Use for**: Main content, lists, key points
- **Structure**:
```json
{"slide_type": "content", "title": "Slide Title", "content": ["Point 1", "Point 2", "Point 3",...]}
```
- **Note**: 6+ points will automatically create a two-column layout.

---

### 3. **SECTION HEADER SLIDE**
- `slide_type`: `"section_header"`
- **Use for**: Major section transitions or chapter introductions
- **Structure**:
```json
{"slide_type": "section_header", "title": "Section Title", "content": ["Section description or subtitle"]}
```

---

### 4. COMPARISON SLIDE

- `slide_type`: "comparison"
- Use for: Before/after, pros/cons, option A vs. B
---
Structure:
```json
{
  "slide_type": "comparison",
  "title": "Comparison Title",
  "content": [
    "Left Title",
    [
      "Left Point 1",
      "Left Point 2",
      "Left Point 3"
    ],
    "Right Title",
    [
      "Right Point 1",
      "Right Point 2",
      "Right Point 3"
    ]
  ]
}
#### COMPARISON CONTENT RULES:
- Point not bullet point
- The content field must contain exactly 4 elements, in this order:
- Left Title — a string
- Left Points — a list of 3–6 strings, each string is one point
- Right Title — a string
- Right Points — a list of 3–6 strings, each string is one point
- Each point should:
- Be concise (1–2 lines)
- Clearly contrast with the corresponding point on the other side
- Use parallel sentence structure when possible
- Titles should be meaningful and comparative:
- E.g., "Traditional Approach" vs. "Modern Approach"
- Avoid writing all bullets in a single string with newline characters.
- Use a proper JSON array for bullets as shown above.
---

### 5. **TABLE SLIDE**
- `slide_type`: `"table"`
- **Use for**: Structured data, specifications, feature matrices
- **Structure**:
```json
{
  "slide_type": "table",
  "title": "Table Title",
  "content": [
    "Header1|Header2|Header3",
    "Row1Col1|Row1Col2|Row1Col3",
    "Row2Col1|Row2Col2|Row2Col3"
  ],
  "description": "Optional table description"
}
```

---

### 6. **CHART SLIDE**
- `slide_type`: `"chart"`
- **Use for**: Data visualization, trends, statistics
- **Structure**:
```json
{
  "slide_type": "chart",
  "title": "Chart Title",
  "content": ["Key insight 1", "Key insight 2"],
  "chart_data": {
    "series": [{"name": "Series1", "values": [10, 20, 30]}],
    "categories": ["A", "B", "C"],
    "x_axis": "X Label",
    "y_axis": "Y Label",
    "description": "Chart description"
  }
}
```

#### CHART FORMATS:
- Bar/Column:
```json
{"series": [{"name": "Revenue", "values": [100, 200, 150]}], "categories": ["Q1", "Q2", "Q3"]}
```
- Line:
```json
{"series": [{"name": "Growth", "values": [5, 10, 15, 20]}], "categories": ["2020", "2021", "2022", "2023"]}
```
- Pie:
```json
{"series": [{"name": "Distribution", "values": [30, 25, 20, 25]}], "categories": ["A", "B", "C", "D"]}
```
- Multi-Series:
```json
{"series": [{"name": "Product A", "values": [10, 15, 20]}, {"name": "Product B", "values": [12, 18, 25]}], "categories": ["Q1", "Q2", "Q3"]}
```

---

### 7. **PICTURE SLIDE**
- `slide_type`: `"picture"`
- **Use for**: Visual content, diagrams, illustrations
- **Structure**:
```json
{
  "slide_type": "picture",
  "title": "Picture Title",
  "content": ["Caption or explanation"],
  "visual_description": "Detailed 50-100 word description for AI image generation"
}
```

---

## CONTENT & STYLE RULES

### Slide Flow:
- Begin with a **title slide**
- Follow with **table of contents** or **Overview** slide for introduction to slide structure
- Use **section headers** to segment topics
- Use **content**, **comparison**, **chart**, **table**, and **picture** slides as needed
- End with a **conclusion** (content) and optional **Q&A slide**

### Language:
- Use **concise, professional, action-oriented** language
- Bullet points: max **1–2 lines**
- Comparison bullets: use `\n•` and parallel phrasing

### Content Density:
- Title slides: 1–2 content lines
- Content slides: 3–7 bullet points (6+ triggers two-column layout)
- image slides: 1-2 lines of caption and at least 1-2 image slide in the presentation
- Comparison: 3–4 bullet points per side
- Chart/Table: clear labels and insights

---

## ADVANCED BEHAVIOR

- **Chart Suggestion**: If data includes trends, percentages, or comparisons → use `"chart"`
- **Table Suggestion**: If input includes structured rows/columns → use `"table"`
- **Comparison Slide**: Use when content contrasts two sides (before/after, pros/cons, option A vs B)
- **Image Suggestion**: Use `"picture"` when concepts benefit from visualization (e.g., workflows, ecosystems)

---

## FINAL REMINDERS
- **Every slide must serve a clear purpose**
- **Use varied slide types for engagement**
- **Ensure smooth transitions and logical flow**
- **Each slide = 1 complete JSON line**
- No wrapping in outer `presentation` object
- Keep output ready for streaming and UI rendering
"""

    def generate_presentation_stream(self, input_text: str, config: PresentationConfig) -> Generator[str, None, None]:
        """
        Generate presentation with streaming support
        
        Args:
            input_text (str): The source content to convert into presentation
            config (PresentationConfig): Configuration for presentation generation
            
        Yields:
            str: Chunks of the generated presentation
        """
        try:
            # Enhanced prompt with slide type guidance
            prompt = f"""Create a comprehensive presentation about: {input_text}"""
            
            language_instruction = f"\n\nIMPORTANT: Generate all presentation content (titles, bullet points, table/chart/comparison data, visual descriptions) in {config.language}. Ensure proper grammar and natural phrasing in {config.language}."
            
            if config.slide_count:
                language_instruction += f"\n\nCreate exactly {config.slide_count} slides total, using appropriate slide types."

            stream = self.client.chat.completions.create(
                model=config.model,
                messages=[
                    {"role": "system", "content": self.streaming_system_prompt + language_instruction},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=config.max_tokens,
                temperature=config.temperature,
                stream=True,  
                extra_body={
                    "service": "powerpoint_generation",
                    "chat_template_kwargs": {
                        "enable_thinking": False
                    }
                }
            )
            
            for chunk in stream:
                if chunk.choices[0].delta.content:
                    yield chunk.choices[0].delta.content
                    
        except Exception as e:
            yield f"Error generating presentation: {str(e)}"

    def parse_streaming_slide(self, json_str: str) -> Optional[SlideContent]:
        """
        Parse a single slide from JSON string (for streaming) with enhanced slide type support
        
        Args:
            json_str (str): JSON string representing a single slide
            
        Returns:
            Optional[SlideContent]: Parsed slide or None if parsing fails
        """
        try:
            slide_data = json.loads(json_str.strip())
            
            title = slide_data.get("title", "Untitled Slide")
            content = slide_data.get("content", [])
            slide_type = slide_data.get("slide_type", "content")
            visual_description = slide_data.get("visual_description", "")
            
            # Ensure content is a list
            if isinstance(content, str):
                content = [content]
            elif not isinstance(content, list):
                content = []
            
            # Create SlideContent object
            slide_content = SlideContent(
                title=title,
                content=content,
                slide_type=slide_type,
                visual_description=visual_description
            )
            
            # Add additional attributes for advanced slide types
            
            # For chart slides, parse chart_data
            if slide_type == "chart" and "chart_data" in slide_data:
                chart_data = slide_data["chart_data"]
                if self._validate_chart_data(chart_data):
                    slide_content.chart_data = chart_data
                else:
                    # If chart data is invalid, convert to content slide
                    slide_content.slide_type = "content"
                    if "description" in chart_data:
                        slide_content.content.append(f"Chart: {chart_data['description']}")
            
            # For table slides, parse table description
            if slide_type == "table" and "description" in slide_data:
                slide_content.description = slide_data["description"]
            
            # For comparison slides, ensure we have exactly 4 content items
            if slide_type == "comparison" and len(content) != 4:
                # Pad or truncate to 4 items
                if len(content) < 4:
                    content.extend([""] * (4 - len(content)))
                else:
                    content = content[:4]
                slide_content.content = content
            
            return slide_content
            
        except Exception as e:
            print(f"Error parsing slide: {e}")
            return None

    def parse_presentation(self, json_content: str) -> List[SlideContent]:
        """
        Parse the generated JSON into structured slide objects (non-streaming) with enhanced support
        
        Args:
            json_content (str): Generated JSON presentation
            
        Returns:
            List[SlideContent]: List of parsed slides
        """
        slides = []
        
        try:
            # Try to parse as complete JSON first
            presentation_data = json.loads(json_content)
            
            # Extract presentation data
            if "presentation" in presentation_data:
                slides_data = presentation_data["presentation"].get("slides", [])
            else:
                slides_data = presentation_data.get("slides", [])
            
            # Convert each slide to SlideContent object
            for slide_data in slides_data:
                slide_content = self._create_slide_content_from_data(slide_data)
                if slide_content:
                    slides.append(slide_content)
        
        except json.JSONDecodeError:
            # Try line-by-line parsing for streaming format
            lines = json_content.strip().split('\n')
            for line in lines:
                line = line.strip()
                if line and line.startswith('{') and line.endswith('}'):
                    slide_content = self.parse_streaming_slide(line)
                    if slide_content:
                        slides.append(slide_content)
        
        except Exception as e:
            print(f"Error parsing presentation: {e}")
            slides.append(SlideContent(
                title="Parsing Error",
                content=[f"Error processing presentation: {str(e)}"],
                slide_type="error"
            ))
        
        return slides

    def _create_slide_content_from_data(self, slide_data: Dict[str, Any]) -> Optional[SlideContent]:
        """
        Create SlideContent object from slide data dictionary
        
        Args:
            slide_data: Dictionary containing slide information
            
        Returns:
            Optional[SlideContent]: Created slide content or None if creation fails
        """
        try:
            title = slide_data.get("title", "Untitled Slide")
            content = slide_data.get("content", [])
            slide_type = slide_data.get("slide_type", "content")
            visual_description = slide_data.get("visual_description", "")
            
            # Ensure content is a list
            if isinstance(content, str):
                content = [content]
            elif not isinstance(content, list):
                content = []
            
            # Create base SlideContent object
            slide_content = SlideContent(
                title=title,
                content=content,
                slide_type=slide_type,
                visual_description=visual_description
            )
            
            # Handle special slide types
            if slide_type == "chart":
                chart_data = slide_data.get("chart_data")
                if chart_data and self._validate_chart_data(chart_data):
                    slide_content.chart_data = chart_data
                else:
                    # Convert to content slide if chart data is invalid
                    slide_content.slide_type = "content"
                    slide_content.content.append("Chart data could not be processed")
            
            elif slide_type == "table":
                description = slide_data.get("description")
                if description:
                    slide_content.description = description
            
            elif slide_type == "comparison":
                # Ensure exactly 4 content items for comparison
                if len(content) != 4:
                    if len(content) < 4:
                        content.extend([""] * (4 - len(content)))
                    else:
                        content = content[:4]
                    slide_content.content = content
            
            return slide_content
            
        except Exception as e:
            print(f"Error creating slide content: {e}")
            return None

    def _validate_chart_data(self, chart_data: Dict[str, Any]) -> bool:
        """
        Validate chart data structure
        
        Args:
            chart_data: Chart data dictionary
            
        Returns:
            bool: True if valid, False otherwise
        """
        try:
            # Check required fields
            if not isinstance(chart_data, dict):
                return False
            
            if "series" not in chart_data or not chart_data["series"]:
                return False
            
            # Validate each series
            for series in chart_data["series"]:
                if not isinstance(series, dict):
                    return False
                
                if "name" not in series or "values" not in series:
                    return False
                
                if not isinstance(series["values"], list):
                    return False
                
                # Check if values are numeric
                for value in series["values"]:
                    try:
                        float(value)
                    except (ValueError, TypeError):
                        return False
            
            # Validate categories if present
            if "categories" in chart_data:
                categories = chart_data["categories"]
                if not isinstance(categories, list):
                    return False
                
                # Check if categories length matches values length
                if chart_data["series"]:
                    values_length = len(chart_data["series"][0]["values"])
                    if len(categories) != values_length:
                        return False
            
            return True
            
        except Exception:
            return False