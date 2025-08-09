from typing import List, Dict, Any, Optional
import io
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.slide import Slide
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_MARK
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from PIL import Image, UnidentifiedImageError
from pptx.dml.color import RGBColor
import mimetypes

from google import genai
from google.genai import types
from config import GEMINI_IMAGE_CONFIG, GEMINI_API_KEY


from models import SlideContent

class ChartManager:
    """Handles chart creation and data analysis with improved visualization"""
    
    def __init__(self):
        self.name = "Chart Manager"

    def determine_chart_type(self, data: Dict[str, Any]) -> tuple:
        """
        Analyze the data structure and determine the most appropriate chart type.
        Returns tuple of (PowerPoint chart type enum, chart_format)
        """
        series_count = len(data["series"])
        categories = data.get("categories", [])

        # Check for XY data
        is_xy_data = False
        for series in data["series"]:
            values = series.get("values", [])
            if values:
                first_value = values[0]
                is_xy_data = isinstance(first_value, (list, tuple)) and len(first_value) == 2
                break

        if is_xy_data:
            return XL_CHART_TYPE.XY_SCATTER, "xy"

        # If we have percentage data that adds up to ~100, suggest pie chart
        if series_count == 1 and categories:
            values = data["series"][0].get("values", [])
            if len(values) <= 8:
                try:
                    total = sum(float(v) for v in values)
                    if 95 <= total <= 105:
                        return XL_CHART_TYPE.PIE, "category"
                except (TypeError, ValueError):
                    pass

        # For time series or trending data, suggest line chart
        if categories and any(
                isinstance(cat, (str, int)) and
                any(term in str(cat).lower() for term in
                    ["date", "time", "year", "month", "quarter", "q1", "q2", "q3", "q4"])
                for cat in categories
        ):
            return XL_CHART_TYPE.LINE, "category"

        # For multiple series comparing values, suggest bar chart
        if series_count > 1 and categories:
            return XL_CHART_TYPE.BAR_CLUSTERED, "category"

        # For model comparisons or large value differences, use column chart
        if categories and any("model" in str(cat).lower() for cat in categories):
            return XL_CHART_TYPE.COLUMN_CLUSTERED, "category"

        # Default to column chart for single series
        return XL_CHART_TYPE.COLUMN_CLUSTERED, "category"

    def _is_small_chart(self, width: float, height: float) -> bool:
        """Determine if chart is considered small based on dimensions"""
        # Convert to inches if needed
        width_inches = width / 914400 if width > 100 else width  # Convert from EMU to inches if needed
        height_inches = height / 914400 if height > 100 else height
        
        # Consider chart small if width < 4 inches or height < 3 inches
        return width_inches < 4 or height_inches < 3

    def _calculate_optimal_layout(self, data: Dict[str, Any], width: float, height: float, 
                                chart_type: XL_CHART_TYPE) -> Dict[str, Any]:
        """Calculate optimal layout settings based on chart size and data"""
        is_small = self._is_small_chart(width, height)
        series_count = len(data["series"])
        categories = data.get("categories", [])
        has_long_labels = any(len(str(cat)) > 10 for cat in categories) if categories else False
        
        layout_config = {
            "legend_position": XL_LEGEND_POSITION.RIGHT,
            "show_axis_titles": True,
            "axis_title_font_size": 10,
            "tick_label_font_size": 9,
            "legend_font_size": 9,
            "rotate_category_labels": False,
            "reduce_axis_titles": False
        }
        
        # Adjust for small charts
        if is_small:
            layout_config.update({
                "axis_title_font_size": 8,
                "tick_label_font_size": 7,
                "legend_font_size": 8,
                "reduce_axis_titles": True  # Lower axis titles for small charts
            })
            
            # For very small charts, consider hiding axis titles or moving legend
            if width < 3 or height < 2.5:
                layout_config["show_axis_titles"] = False
                if series_count <= 2:
                    layout_config["legend_position"] = XL_LEGEND_POSITION.BOTTOM
        
        # Adjust for multiple series
        if series_count > 3:
            layout_config["legend_position"] = XL_LEGEND_POSITION.BOTTOM
            if is_small:
                layout_config["legend_font_size"] = 7
        
        # Adjust for long category labels
        if has_long_labels:
            layout_config["rotate_category_labels"] = True
            if is_small:
                layout_config["tick_label_font_size"] = max(6, layout_config["tick_label_font_size"] - 1)
        
        # Special handling for pie charts
        if chart_type == XL_CHART_TYPE.PIE:
            layout_config["show_axis_titles"] = False
            layout_config["legend_position"] = XL_LEGEND_POSITION.RIGHT if not is_small else XL_LEGEND_POSITION.BOTTOM
        
        return layout_config

    def _is_pie_chart(self, chart_type: XL_CHART_TYPE) -> bool:
        """Check if the chart type is a pie chart variant"""
        pie_chart_types = [
            XL_CHART_TYPE.PIE,
            XL_CHART_TYPE.PIE_EXPLODED,
            XL_CHART_TYPE.PIE_OF_PIE,
            XL_CHART_TYPE.DOUGHNUT,
            XL_CHART_TYPE.DOUGHNUT_EXPLODED,
        ]
        return chart_type in pie_chart_types

    def _configure_chart_axes(self, chart, data: Dict[str, Any], layout_config: Dict[str, Any], chart_type: XL_CHART_TYPE):
        """Configure chart axes - handles different chart types appropriately"""
        
        # Skip axis configuration for pie charts (they don't have axes)
        if self._is_pie_chart(chart_type):
            return
            
        try:
            # Configure axis titles with size-appropriate handling
            if layout_config["show_axis_titles"]:
                # X-axis title (category axis)
                if "x_axis" in data and data["x_axis"] and hasattr(chart, 'category_axis'):
                    try:
                        chart.category_axis.axis_title.text_frame.text = data["x_axis"]
                        chart.category_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(layout_config["axis_title_font_size"])
                        
                        # For small charts, reduce axis title positioning
                        if layout_config["reduce_axis_titles"]:
                            chart.category_axis.axis_title.text_frame.margin_top = Inches(0.05)
                            chart.category_axis.axis_title.text_frame.margin_bottom = Inches(0.05)
                    except AttributeError:
                        pass
                        
                # Y-axis title (value axis)
                if "y_axis" in data and data["y_axis"] and hasattr(chart, 'value_axis'):
                    try:
                        chart.value_axis.axis_title.text_frame.text = data["y_axis"]
                        chart.value_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(layout_config["axis_title_font_size"])
                        
                        # For small charts, reduce axis title positioning
                        if layout_config["reduce_axis_titles"]:
                            chart.value_axis.axis_title.text_frame.margin_left = Inches(0.05)
                            chart.value_axis.axis_title.text_frame.margin_right = Inches(0.05)
                    except AttributeError:
                        pass

            # Configure tick labels
            try:
                # Category axis (X-axis) labels
                if hasattr(chart, 'category_axis'):
                    chart.category_axis.tick_labels.font.size = Pt(layout_config["tick_label_font_size"])
                    if layout_config["rotate_category_labels"]:
                        chart.category_axis.tick_labels.orientation = -45  # Rotate labels
                
                # Value axis (Y-axis) labels
                if hasattr(chart, 'value_axis'):
                    chart.value_axis.tick_labels.font.size = Pt(layout_config["tick_label_font_size"])
            except AttributeError:
                pass

            # Format large numbers on value axis for better readability
            if hasattr(chart, 'value_axis'):
                try:
                    # Check if we have large numbers (> 1000)
                    max_value = 0
                    for series in data["series"]:
                        for value in series["values"]:
                            try:
                                if isinstance(value, (list, tuple)):
                                    max_value = max(max_value, float(value[1]))  # Y value for XY charts
                                else:
                                    max_value = max(max_value, float(value))
                            except (ValueError, TypeError):
                                continue
                    
                    # Format axis based on value range
                    if max_value > 1000000:
                        chart.value_axis.tick_labels.number_format = '#,##0,,"M"'  # Millions
                    elif max_value > 1000:
                        chart.value_axis.tick_labels.number_format = '#,##0,"K"'   # Thousands
                    else:
                        chart.value_axis.tick_labels.number_format = '#,##0'
                        
                except (AttributeError, Exception):
                    # If formatting fails, continue without it
                    pass

        except Exception as e:
            print(f"Warning: Could not configure chart axes: {e}")

    def _configure_chart_appearance(self, chart, layout_config: Dict[str, Any], width: float, height: float, chart_type: XL_CHART_TYPE):
        """Configure chart appearance and styling"""
        
        try:
            # Additional optimizations for small charts
            if self._is_small_chart(width, height):
                try:
                    # Reduce plot area margins for better space utilization
                    chart.plot_area.left = Inches(0.3)
                    chart.plot_area.top = Inches(0.2)
                    
                    # For non-pie charts, configure gridlines
                    if not self._is_pie_chart(chart_type):
                        # Hide minor gridlines for cleaner look
                        if hasattr(chart, 'value_axis'):
                            chart.value_axis.minor_tick_mark = XL_TICK_MARK.NONE
                        if hasattr(chart, 'category_axis'):
                            chart.category_axis.minor_tick_mark = XL_TICK_MARK.NONE
                        
                        # Reduce major gridlines opacity
                        if hasattr(chart, 'value_axis') and hasattr(chart.value_axis, 'major_gridlines'):
                            chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(220, 220, 220)
                            
                except AttributeError:
                    pass

            # Configure pie chart specific settings
            if self._is_pie_chart(chart_type):
                try:
                    # Enable data labels for pie charts
                    plot = chart.plots[0]
                    plot.has_data_labels = True
                    data_labels = plot.data_labels
                    
                    # Show category name and percentage
                    data_labels.show_category_name = True
                    data_labels.show_percentage = True
                    data_labels.show_value = False
                    
                    # Set font size for data labels
                    data_labels.font.size = Pt(layout_config["tick_label_font_size"])
                    
                except AttributeError:
                    pass

        except Exception as e:
            print(f"Warning: Could not configure chart appearance: {e}")

    def add_chart_to_slide(self, slide, chart_type: XL_CHART_TYPE, data: Dict[str, Any],
                           chart_format: str = "category", left: float = Inches(0.5), 
                           top: float = Inches(2.5), width: float = Inches(5.5), 
                           height: float = Inches(4)):
        """Add a chart to the slide with the specified data and optimized layout."""
        
        try:
            # Calculate optimal layout configuration
            layout_config = self._calculate_optimal_layout(data, width, height, chart_type)
            
            if chart_format == "category":
                chart_data = CategoryChartData()
                chart_data.categories = data.get("categories", [])

                # Add each series
                for series in data["series"]:
                    # Ensure values are numeric and handle large numbers
                    values = []
                    for value in series["values"]:
                        try:
                            # Convert to float to handle both int and float values
                            numeric_value = float(value)
                            values.append(numeric_value)
                        except (ValueError, TypeError):
                            # If conversion fails, use 0 as fallback
                            values.append(0)
                    
                    chart_data.add_series(series["name"], values)

            elif chart_format == "xy":
                chart_data = XyChartData()

                # Add each series
                for series in data["series"]:
                    series_data = chart_data.add_series(series["name"])
                    for x, y in series["values"]:
                        try:
                            series_data.add_data_point(float(x), float(y))
                        except (ValueError, TypeError):
                            # Skip invalid data points
                            continue

            # Add and configure the chart
            graphic_frame = slide.shapes.add_chart(
                chart_type, left, top, width, height, chart_data
            )
            chart = graphic_frame.chart

            # Configure legend with optimal positioning
            chart.has_legend = True
            chart.legend.position = layout_config["legend_position"]
            
            # Apply legend font size
            try:
                chart.legend.font.size = Pt(layout_config["legend_font_size"])
            except AttributeError:
                pass

            # Configure axes (skips pie charts automatically)
            self._configure_chart_axes(chart, data, layout_config, chart_type)
            
            # Configure chart appearance
            self._configure_chart_appearance(chart, layout_config, width, height, chart_type)

            return chart
            
        except Exception as e:
            print(f"Error creating chart: {e}")
            # Return None to indicate chart creation failed
            return None

class VisionManager:
    """Handles AI image generation using Gemini"""

    def __init__(self):
        self.api_key = GEMINI_IMAGE_CONFIG["api_key"] or GEMINI_API_KEY
        self.model = GEMINI_IMAGE_CONFIG["model"]
        self.enabled = GEMINI_IMAGE_CONFIG["enabled"]
        self.image_width = GEMINI_IMAGE_CONFIG["default_image_size"]["width"]
        self.image_height = GEMINI_IMAGE_CONFIG["default_image_size"]["height"]
        self.temp_directory = GEMINI_IMAGE_CONFIG["temp_directory"]
        self.supported_formats = GEMINI_IMAGE_CONFIG["supported_formats"]
        self.response_modalities = GEMINI_IMAGE_CONFIG["response_modalities"]
        
        # Initialize Gemini client
        if self.enabled and self.api_key:
            self.client = genai.Client(api_key=self.api_key)

    def generate_and_save_image(self, prompt: str, output_path: str) -> str:
        """Generate an image using Gemini and save it to the specified path."""

        if not self.enabled or not self.api_key:
            raise ValueError("Gemini image generation is not properly configured or disabled.")

        if not hasattr(self, 'client'):
            raise ValueError("Gemini client not initialized.")

        try:
            # Prepare the content for Gemini
            contents = [
                types.Content(
                    role="user",
                    parts=[
                        types.Part.from_text(text=f"Generate a high-quality image for: {prompt} don't include any text in the image."),
                    ],
                ),
            ]

            # Configure generation settings
            generate_content_config = types.GenerateContentConfig(
                response_modalities=self.response_modalities,
            )

            # Generate the image
            response_chunks = list(self.client.models.generate_content_stream(
                model=self.model,
                contents=contents,
                config=generate_content_config,
            ))

            # Process the response to find image data
            image_data = None
            for chunk in response_chunks:
                if (
                    chunk.candidates is not None
                    and chunk.candidates[0].content is not None
                    and chunk.candidates[0].content.parts is not None
                ):
                    for part in chunk.candidates[0].content.parts:
                        if (part.inline_data and part.inline_data.data):
                            image_data = part.inline_data.data
                            mime_type = part.inline_data.mime_type
                            break
                    if image_data:
                        break

            if not image_data:
                raise ValueError("No image data received from Gemini API")

            # Ensure the output directory exists
            os.makedirs(os.path.dirname(output_path), exist_ok=True)

            # Determine file extension from MIME type
            file_extension = mimetypes.guess_extension(mime_type)
            if file_extension and not output_path.endswith(file_extension):
                output_path = output_path.rsplit('.', 1)[0] + file_extension

            # Save the image data
            with open(output_path, 'wb') as f:
                f.write(image_data)

            return output_path

        except Exception as e:
            raise ValueError(f"Failed to generate image with Gemini: {str(e)}")

class SlideGenerator:
    """Enhanced slide generator with advanced slide types and AI image generation"""
    
    # Slide layout constants
    SLIDE_LAYOUT_TITLE = 0
    SLIDE_LAYOUT_TITLE_AND_CONTENT = 1
    SLIDE_LAYOUT_SECTION_HEADER = 2
    SLIDE_LAYOUT_TWO_CONTENT = 3
    SLIDE_LAYOUT_COMPARISON = 4
    SLIDE_LAYOUT_TITLE_ONLY = 5
    SLIDE_LAYOUT_BLANK = 6
    SLIDE_LAYOUT_CONTENT_WITH_CAPTION = 7
    SLIDE_LAYOUT_PICTURE_WITH_CAPTION = 8

    def __init__(self):
        self.chart_manager = ChartManager()
        self.vision_manager = VisionManager()

    def create_presentation(self, slides: List[SlideContent], template_path: str = None) -> bytes:
        """Create PowerPoint file and return bytes, use template if available"""
        if template_path and os.path.exists(template_path):
            prs = Presentation(template_path)
        else:
            prs = Presentation()

        # Create first slide as title slide
        if slides:
            self._create_title_slide(prs, slides[0])

        # Content slides (skip first slide since it's the title)
        for slide_content in slides[1:]:
            if slide_content.slide_type in ["bullet_points", "content"]:
                self._create_bullet_slide(prs, slide_content)
            elif slide_content.slide_type == "section_header":
                self._create_section_header_slide(prs, slide_content)
            elif slide_content.slide_type == "comparison":
                self._create_comparison_slide(prs, slide_content)
            elif slide_content.slide_type == "table":
                self._create_table_slide(prs, slide_content)
            elif slide_content.slide_type == "chart":
                # Extract chart_data from slide_content if available
                chart_data = getattr(slide_content, 'chart_data', None)
                self._create_chart_slide(prs, slide_content, chart_data)
            elif slide_content.slide_type == "picture":
                self._create_picture_slide(prs, slide_content)
            else:
                self._create_title_slide(prs, slide_content)

        pptx_io = io.BytesIO()
        prs.save(pptx_io)
        pptx_io.seek(0)
        return pptx_io.getvalue()

    def _auto_resize_text(self, shape, min_font_size=10, max_font_size=44):
        """
        Advanced auto-resize method using python-pptx's built-in auto-fit feature
        
        Args:
            shape: The shape containing the text
            min_font_size: Minimum font size (default: 10)
            max_font_size: Maximum font size (default: 44)
        """
        if not shape.has_text_frame:
            return
        
        text_frame = shape.text_frame
        if not text_frame.text.strip():
            return
        
        # Enable auto-fit to shape
        text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        text_frame.word_wrap = True
        
        # Set margins to give some breathing room
        text_frame.margin_left = Inches(0.1)
        text_frame.margin_right = Inches(0.1)
        text_frame.margin_top = Inches(0.05)
        text_frame.margin_bottom = Inches(0.05)
        
        # Set initial font size
        for paragraph in text_frame.paragraphs:
            for run in paragraph.runs:
                if not run.font.size or run.font.size > Pt(max_font_size):
                    run.font.size = Pt(max_font_size)
        
        # PowerPoint will automatically adjust the font size to fit
        # But we can enforce minimum font size
        for paragraph in text_frame.paragraphs:
            for run in paragraph.runs:
                if run.font.size and run.font.size < Pt(min_font_size):
                    run.font.size = Pt(min_font_size)
                    # If we hit minimum, we might need to enable text overflow
                    text_frame.auto_size = MSO_AUTO_SIZE.NONE
                    
    def _add_formatted_bullets(self, text_frame, text_block):
        """
        Process a text block and add paragraphs with proper bullet indentation
        using ASCII code detection for new lines and tabs
        """
        # Normalize line endings
        normalized_text = text_block.replace('\r\n', '\n').replace('\r', '\n')
        lines = normalized_text.split('\n')

        # Clear any existing text
        if text_frame.paragraphs:
            p = text_frame.paragraphs[0]
            p.text = ""
        else:
            p = text_frame.add_paragraph()

        # Process the first line separately
        if lines and lines[0].strip():
            first_line = lines[0]
            level = 0
            while first_line and ord(first_line[0]) == 9:  # ASCII 9 is tab
                level += 1
                first_line = first_line[1:]
            p.text = first_line.strip()
            p.level = level

        # Process remaining lines
        for line in lines[1:]:
            if not line.strip():
                continue  # Skip empty lines

            level = 0
            while line and ord(line[0]) == 9:  # ASCII 9 is tab
                level += 1
                line = line[1:]

            p = text_frame.add_paragraph()
            p.text = line.strip()
            p.level = level

    def _add_content_beside_element(self, slide, slide_content: SlideContent, 
                                  content_left: float = Inches(7), 
                                  content_top: float = Inches(3),
                                  content_width: float = Inches(5), 
                                  content_height: float = Inches(4)):
        """Add slide content as text beside chart or table"""
        if slide_content.content and any(str(item).strip() for item in slide_content.content):
            # Create a text box for the content
            textbox = slide.shapes.add_textbox(content_left, content_top, content_width, content_height)
            text_frame = textbox.text_frame
            text_frame.word_wrap = True
            text_frame.auto_size = None
            
            # Add content header
            p = text_frame.paragraphs[0]
            p.text = "Key Points:"
            p.font.bold = True
            p.font.size = Pt(17)
            
            # Add content items
            for item in slide_content.content:
                content_str = str(item).strip()
                if content_str:
                    p = text_frame.add_paragraph()
                    # Remove bullet points if they exist and add our own formatting
                    clean_content = content_str.replace("•", "").replace("-", "").strip()
                    p.text = f"• {clean_content}"
                    p.font.size = Pt(14)
                    p.space_after = Pt(6)

    def _create_section_header_slide(self, prs: Presentation, slide_content: SlideContent):
        """Create a section header slide with auto-resizing text"""
        slide_layout = prs.slide_layouts[self.SLIDE_LAYOUT_SECTION_HEADER]
        slide = prs.slides.add_slide(slide_layout)

        # Set the header with auto-resize (larger font)
        header_shape = slide.shapes.title
        header_shape.text = slide_content.title
        self._auto_resize_text(header_shape, min_font_size=24, max_font_size=44)

        # Set the subtitle if available with auto-resize (smaller font)
        if slide_content.content and len(slide_content.content) > 0:
            subtitle_shape = slide.placeholders[1]
            subtitle_shape.text = slide_content.content[0]
            self._auto_resize_text(subtitle_shape, min_font_size=10, max_font_size=20)

    def _create_comparison_slide(self, prs: Presentation, slide_content: SlideContent):
        """Create a comparison slide with multiple comparison points"""

        slide_layout = prs.slide_layouts[self.SLIDE_LAYOUT_COMPARISON]
        slide = prs.slides.add_slide(slide_layout)

        # Title setup
        title_shape = slide.shapes.title
        text_frame = title_shape.text_frame
        text_frame.clear()
        p = text_frame.paragraphs[0]
        run = p.add_run()
        run.text = slide_content.title
        run.font.bold = True

        def style_title(shape, text):
            text_frame = shape.text_frame
            text_frame.clear()
            p = text_frame.paragraphs[0]
            run = p.add_run()
            run.text = text
            run.font.size = Pt(24)
            run.font.bold = True

        def style_content_list(shape, points: list, font_size=16, bold=True):
            text_frame = shape.text_frame
            text_frame.clear()
            for i, point in enumerate(points):
                p = text_frame.add_paragraph() if i > 0 else text_frame.paragraphs[0]
                run = p.add_run()
                run.text = point.strip()
                run.font.size = Pt(font_size)

        # Check structure
        if (
            len(slide_content.content) == 4
            and isinstance(slide_content.content[1], list)
            and isinstance(slide_content.content[3], list)
        ):
            left_title, left_points, right_title, right_points = slide_content.content

            style_title(slide.placeholders[1], left_title)
            style_content_list(slide.placeholders[2], left_points)

            style_title(slide.placeholders[3], right_title)
            style_content_list(slide.placeholders[4], right_points)


        else:
            raise ValueError("❌ Invalid content structure for comparison slide.")

    def _create_table_slide(self, prs: Presentation, slide_content: SlideContent):
            """Create a slide with a centered table and description underneath"""
            slide_layout = prs.slide_layouts[self.SLIDE_LAYOUT_TITLE_ONLY]
            slide = prs.slides.add_slide(slide_layout)

            # Set the title
            title_shape = slide.shapes.title
            title_shape.text = slide_content.title

            # Parse table data
            if slide_content.content and len(slide_content.content) > 1:
                headers = slide_content.content[0].split('|')
                rows = [row.split('|') for row in slide_content.content[1:]]

                num_rows = len(rows) + 1
                num_cols = len(headers)

                # Size of each row and column
                width_per_col = Inches(2)
                height_per_row = Inches(0.4)

                table_width = width_per_col * num_cols
                table_height = height_per_row * num_rows

                # Slide size
                slide_width = prs.slide_width
                slide_height = prs.slide_height

                # Centered position for table (adjusted to leave space for description)
                x = (slide_width - table_width) / 2
                y = Inches(3)  # Start higher to leave space for description

                # Create the table
                shape = slide.shapes.add_table(
                    num_rows, num_cols, x, y,
                    table_width, table_height
                )
                table = shape.table

                # Add headers
                for col_idx, header in enumerate(headers):
                    cell = table.cell(0, col_idx)
                    cell.text = str(header).strip()
                    paragraph = cell.text_frame.paragraphs[0]
                    paragraph.font.bold = True
                    paragraph.font.size = Pt(11)

                # Add rows
                for row_idx, row_data in enumerate(rows, start=1):
                    for col_idx, cell_value in enumerate(row_data):
                        if col_idx < num_cols:
                            cell = table.cell(row_idx, col_idx)
                            cell.text = str(cell_value).strip()
                            paragraph = cell.text_frame.paragraphs[0]
                            paragraph.font.size = Pt(10)

                # Add description under the table if it exists
                if hasattr(slide_content, 'description') and slide_content.description and slide_content.description.strip():
                    # Calculate position for description (under the table)
                    description_y = y + table_height + Inches(0.2)  # Add some spacing
                    description_width = table_width
                    description_height = Inches(1.5)  # Adjust as needed
                    
                    # Ensure description fits within slide boundaries
                    available_height = slide_height - description_y - Inches(0.1)  # Leave bottom margin
                    if description_height > available_height:
                        description_height = available_height

                    # Create text box for description
                    description_textbox = slide.shapes.add_textbox(
                        x, description_y, description_width, description_height
                    )
                    description_text_frame = description_textbox.text_frame
                    description_text_frame.word_wrap = True
                    description_text_frame.auto_size = None
                    
                    # Set description text
                    p = description_text_frame.paragraphs[0]
                    p.text = slide_content.description
                    p.font.size = Pt(12)
                    p.font.italic = True
                    
                    # Center align the description
                    p.alignment = PP_ALIGN.CENTER
                    
                    # Set text color to a subtle gray
                    p.font.color.rgb = RGBColor(102, 102, 102)  # Gray color

    def _create_chart_slide(self, prs: Presentation, slide_content: SlideContent, chart_data: Dict[str, Any] = None):
        """Create a slide with a chart and content beside it"""
        slide_layout = prs.slide_layouts[self.SLIDE_LAYOUT_TITLE_ONLY]
        slide = prs.slides.add_slide(slide_layout)

        # Set the title
        title_shape = slide.shapes.title
        title_shape.text = slide_content.title

        # Use provided chart_data or try to extract from slide_content
        if not chart_data:
            # Check if slide_content has chart_data attribute
            if hasattr(slide_content, 'chart_data') and slide_content.chart_data:
                chart_data = slide_content.chart_data
            # Try to parse chart data from content
            elif slide_content.content:
                # This is a simplified example - you might want to implement more sophisticated parsing
                chart_data = {
                    "series": [{
                        "name": "Sample Data",
                        "values": [10, 20, 30, 40, 50]
                    }],
                    "categories": ["A", "B", "C", "D", "E"]
                }

        if chart_data:
            chart_type, chart_format = self.chart_manager.determine_chart_type(chart_data)
            
            # Position chart on the left side
            chart_left = Inches(0.5)
            chart_top = Inches(2.75)
            chart_width = Inches(6.5)
            chart_height = Inches(4)
            
            created_chart = self.chart_manager.add_chart_to_slide(
                slide, chart_type, chart_data, chart_format,
                left=chart_left, top=chart_top, width=chart_width, height=chart_height
            )
            
            # If chart creation failed, add a text placeholder explaining the issue
            if created_chart is None:
                # Add a text box with chart description
                textbox = slide.shapes.add_textbox(chart_left, chart_top, chart_width, chart_height)
                text_frame = textbox.text_frame
                text_frame.text = "Chart could not be created."
                
                # Add chart description if available
                if "description" in chart_data:
                    p = text_frame.add_paragraph()
                    p.text = f"\nDescription: {chart_data['description']}"
                
                # Add data summary
                if "series" in chart_data and chart_data["series"]:
                    p = text_frame.add_paragraph()
                    series = chart_data["series"][0]
                    p.text = f"\nData: {series['name']}"
                    if "categories" in chart_data:
                        for i, (cat, val) in enumerate(zip(chart_data["categories"], series["values"])):
                            p = text_frame.add_paragraph()
                            p.text = f"  {cat}: {val:,}"
        else:
            # No chart data available, add placeholder text
            textbox = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(5.5), Inches(4))
            text_frame = textbox.text_frame
            text_frame.text = "No chart data available."

        # Add content beside the chart
        self._add_content_beside_element(slide, slide_content)

    def _create_picture_slide(self, prs: Presentation, slide_content: SlideContent, image_path: str = None):
        """Create a slide with a picture and caption"""
        try:
            slide_layout = prs.slide_layouts[self.SLIDE_LAYOUT_PICTURE_WITH_CAPTION]
            slide = prs.slides.add_slide(slide_layout)
        except IndexError:
            # Fallback to title only layout if picture layout not available
            slide_layout = prs.slide_layouts[self.SLIDE_LAYOUT_TITLE_ONLY]
            slide = prs.slides.add_slide(slide_layout)

        # Set the title
        title_shape = slide.shapes.title
        title_shape.text = slide_content.title

        # If no image_path provided, try to generate one from visual_description
        if not image_path and hasattr(slide_content, 'visual_description') and slide_content.visual_description:
            try:
                # Generate filename from title
                safe_filename = "".join(c for c in slide_content.title if c.isalnum() or c in (' ', '-', '_')).rstrip()
                image_filename = f"{safe_filename[:30]}.png"
                temp_image_dir = "temp_images"
                os.makedirs(temp_image_dir, exist_ok=True)
                image_path = os.path.join(temp_image_dir, image_filename)
                
                # Generate image using AI
                self.vision_manager.generate_and_save_image(slide_content.visual_description, image_path)
            except Exception as e:
                print(f"Failed to generate image: {e}")
                image_path = None

        # Insert picture if available
        if image_path and os.path.exists(image_path):
            try:
                placeholder = slide.placeholders[1]
                picture = placeholder.insert_picture(image_path)
                
                # Maintain aspect ratio
                self._adjust_picture_aspect_ratio(picture)
                
                # Set caption if available
                if len(slide_content.content) > 0:
                    caption = slide.placeholders[2]
                    caption.text = slide_content.content[0]
                    
            except Exception as e:
                print(f"Failed to insert picture: {e}")

    def _adjust_picture_aspect_ratio(self, picture):
        """Adjust picture to maintain aspect ratio within placeholder"""
        try:
            # Get placeholder dimensions
            available_width = picture.width
            available_height = picture.height

            # Get original image dimensions
            image_width, image_height = picture.image.size

            # Calculate aspect ratios
            placeholder_aspect_ratio = float(available_width) / float(available_height)
            image_aspect_ratio = float(image_width) / float(image_height)

            # Store initial position
            pos_left, pos_top = picture.left, picture.top

            # Remove cropping
            picture.crop_top = 0
            picture.crop_left = 0
            picture.crop_bottom = 0
            picture.crop_right = 0

            # Adjust dimensions based on aspect ratio
            if placeholder_aspect_ratio > image_aspect_ratio:
                # Placeholder is wider - adjust width down
                picture.width = int(image_aspect_ratio * available_height)
                picture.height = available_height
            else:
                # Placeholder is taller - adjust height down
                picture.height = int(available_width / image_aspect_ratio)
                picture.width = available_width

            # Center the image
            picture.left = pos_left + int((available_width - picture.width) / 2)
            picture.top = pos_top + int((available_height - picture.height) / 2)
            
        except Exception as e:
            print(f"Failed to adjust picture aspect ratio: {e}")

    @staticmethod
    def _create_bullet_slide(prs: Presentation, slide_content: SlideContent):
        """Create bullet point slides with enhanced formatting"""
        valid_points = [str(point).replace("•", "").strip() for point in slide_content.content if point and str(point).strip()]
        if len(valid_points) >= 6:
            SlideGenerator._create_two_column_bullet_slide(prs, slide_content, valid_points)
        else:
            SlideGenerator._create_single_column_bullet_slide(prs, slide_content, valid_points)

    @staticmethod
    def _create_single_column_bullet_slide(prs: Presentation, slide_content: SlideContent, valid_points: list):
        bullet_slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(bullet_slide_layout)
 
        # Title
        title = slide.shapes.title
        title.text = slide_content.title
        title_paragraph = title.text_frame.paragraphs[0]
        if title_paragraph.runs:
            title_paragraph.runs[0].font.bold = True
 
        # Content
        content_placeholder = slide.placeholders[1]
        tf = content_placeholder.text_frame
        tf.clear()
 
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
 
        if valid_points:
            for point in valid_points:
                p = tf.add_paragraph()
                p.text = point
                p.level = 0
        else:
            p = tf.add_paragraph()
            p.text = "(No content)"
            p.level = 0
    
    @staticmethod
    def _create_two_column_bullet_slide(prs: Presentation, slide_content: SlideContent, valid_points: list):
        two_col_layout = prs.slide_layouts[3] if len(prs.slide_layouts) > 3 else prs.slide_layouts[1]
        slide = prs.slides.add_slide(two_col_layout)
 
        # Title
        title = slide.shapes.title
        title.text = slide_content.title
        title_paragraph = title.text_frame.paragraphs[0]
        if title_paragraph.runs:
            title_paragraph.runs[0].font.bold = True
 
        # Placeholders
        left_placeholder = slide.placeholders[1]
        right_placeholder = slide.placeholders[2] if len(slide.placeholders) > 2 else left_placeholder
 
        for placeholder in [left_placeholder, right_placeholder]:
            tf = placeholder.text_frame
            tf.clear()
            tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
 
        mid = len(valid_points) // 2 + len(valid_points) % 2
        left_points = valid_points[:mid]
        right_points = valid_points[mid:]
 
        for point in left_points:
            p = left_placeholder.text_frame.add_paragraph()
            p.text = point
            p.level = 0
 
        for point in right_points:
            p = right_placeholder.text_frame.add_paragraph()
            p.text = point
            p.level = 0

    @staticmethod
    def _create_title_slide(prs: Presentation, slide_content: SlideContent):
        title_slide_layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(title_slide_layout)
        title_shape = slide.shapes.title
        subtitle_shape = slide.placeholders[1] if len(slide.placeholders) > 1 else None
 
        title_shape.text = slide_content.title
 
        # Căn giữa theo chiều dọc
        title_shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
 
        # Giảm kích thước font nếu title dài
        run = title_shape.text_frame.paragraphs[0].runs[0]
        title_length = len(slide_content.title)
        if title_length > 100:
            run.font.size = Pt(24)
        elif title_length > 60:
            run.font.size = Pt(32)
        else:
            run.font.size = Pt(40)
 
        run.font.bold = True
 
        if subtitle_shape and slide_content.content:
            subtitle_shape.text = slide_content.content[0]
