import streamlit as st
import time
import os
import json
from typing import List
from datetime import datetime
from PIL import Image

from models import SlideContent
from config import LANGUAGE_OPTIONS, EXAMPLE_TOPICS, SUPPORTED_FILE_TYPES

class UIComponents:
    """UI component methods and styling"""
    
    @staticmethod
    def apply_custom_css():
        """Apply custom CSS styling"""
        st.markdown("""
        <style>
        .slide-card {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            border-radius: 15px;
            padding: 20px;
            margin: 10px 0;
            color: white;
            box-shadow: 0 8px 16px rgba(0,0,0,0.1);
            border-left: 5px solid #4CAF50;
        }
        .slide-title {
            color: #fff;
            font-size: 1.5em;
            font-weight: bold;
            margin-bottom: 15px;
            text-align: center;
            border-bottom: 2px solid rgba(255,255,255,0.3);
            padding-bottom: 10px;
        }
        .slide-content {
            background: rgba(255,255,255,0.1);
            border-radius: 10px;
            padding: 15px;
            margin-top: 10px;
        }
        .visual-description {
            background: rgba(76, 175, 80, 0.2);
            border-radius: 10px;
            padding: 15px;
            margin-top: 10px;
            border-left: 3px solid #4CAF50;
        }
        .visual-title {
            color: #4CAF50;
            font-weight: bold;
            margin-bottom: 8px;
            font-size: 0.9em;
        }
        .visual-text {
            font-size: 0.85em;
            line-height: 1.4;
            opacity: 0.9;
        }
        .slide-number {
            background: #4CAF50;
            color: white;
            padding: 5px 15px;
            border-radius: 20px;
            font-weight: bold;
            display: inline-block;
            margin-bottom: 10px;
        }
        .title-only-card {
            text-align: center;
            padding: 30px 20px;
        }
        .content-item {
            margin: 8px 0;
            padding: 5px 0;
            border-bottom: 1px solid rgba(255,255,255,0.1);
        }
        .content-item:last-child {
            border-bottom: none;
        }
        .file-info {
            background: #e3f2fd;
            border-radius: 8px;
            padding: 10px;
            margin: 10px 0;
            border-left: 4px solid #2196f3;
        }
        .template-preview {
            border: 2px solid #ddd;
            border-radius: 8px;
            padding: 5px;
            text-align: center;
            transition: border-color 0.3s;
        }
        .template-preview:hover {
            border-color: #4CAF50;
        }
        .template-preview.selected {
            border-color: #4CAF50;
            background-color: #f0f8f0;
        }
        </style>
        """, unsafe_allow_html=True)
    
    @staticmethod
    def display_header():
        """Display application header"""
        st.title("📊 Presentation Generator")
        st.markdown("Transform your ideas into professional presentations with AI")
        st.divider()
    
    @staticmethod
    def display_sidebar_settings():
        """Display presentation settings in sidebar (without template selection)"""
        with st.sidebar:
            st.markdown("## ⚙️ Settings")
            
            # Slide count settings
            slide_count = UIComponents._display_slide_count_settings()
            
            # Language selection
            selected_language = UIComponents._display_language_settings()
            
            st.divider()
            
            # History section in sidebar
            UIComponents._display_sidebar_history()

        # Return None for template since it's no longer selected here
        return slide_count, selected_language, None
    
    @staticmethod
    def _display_slide_count_settings():
        """Display slide count settings"""
        st.markdown("**Number of Slides**")
        
        slide_count_option = st.selectbox(
            "Number of Slides",
            options=["Auto (AI decides)"] + ["1 card"] + [f"{i} cards" for i in range(2, 26)],
            index=0,  # Default to Auto
            label_visibility="collapsed"
        )

        return None if slide_count_option == "Auto (AI decides)" else int(slide_count_option.split()[0])
    
    @staticmethod
    def _display_language_settings():
        """Display language selection settings"""
        st.markdown("**Language**")
        
        selected_language = st.selectbox(
            "Language",
            options=list(LANGUAGE_OPTIONS.keys()),
            format_func=lambda x: LANGUAGE_OPTIONS[x],
            index=0,  # Default to English
            label_visibility="collapsed",
            help="Select the language for slide content generation"
        )
        
        return selected_language

    @staticmethod
    def display_template_selection():
        """Display template selection with preview images - user must choose each time"""
        st.markdown("### 🎨 Choose Template")
        st.markdown("Select a template design for your presentation:")
        
        design_folder = "Designs"
        preview_folder = "Designs/Preview"
        
        # Get available templates
        design_files = sorted([f for f in os.listdir(design_folder) if f.endswith(".potx") or f.endswith(".pptx")])
        
        if not design_files:
            st.error("No template files found in Designs folder")
            return None
        
        # Initialize template selection state for current session only
        if 'current_selected_template' not in st.session_state:
            st.session_state.current_selected_template = None
        
        # Create columns for template previews (4 per row)
        cols_per_row = 4
        
        for i in range(0, len(design_files), cols_per_row):
            cols = st.columns(cols_per_row)
            
            for j, col in enumerate(cols):
                template_idx = i + j
                if template_idx < len(design_files):
                    template_file = design_files[template_idx]
                    template_name = os.path.splitext(template_file)[0]
                    preview_path = os.path.join(preview_folder, f"{template_name}.png")
                    
                    with col:
                        # Display template name
                        st.markdown(f"**Template {template_idx + 1}**")
                        
                        # Display preview image if available
                        if os.path.exists(preview_path):
                            try:
                                preview_image = Image.open(preview_path)
                                st.image(preview_image, use_container_width=True)
                            except Exception as e:
                                st.error(f"Error loading preview image: {e}")
                                st.markdown("*Preview not available*")
                        else:
                            # Show placeholder if preview doesn't exist
                            st.markdown("""
                            <div style="background: #f0f0f0; height: 150px; display: flex; 
                                       align-items: center; justify-content: center; 
                                       border-radius: 8px; margin-bottom: 10px;">
                                <span style="color: #666;">Preview not available</span>
                            </div>
                            """, unsafe_allow_html=True)
                        
                        # Selection button with visual feedback
                        is_selected = st.session_state.current_selected_template == template_idx
                        button_type = "primary" if is_selected else "secondary"
                        button_text = f"✅ Selected" if is_selected else f"Select Template {template_idx + 1}"
                        
                        if st.button(button_text, 
                                   key=f"template_{template_idx}",
                                   type=button_type,
                                   use_container_width=True):
                            st.session_state.current_selected_template = template_idx
                            st.rerun()
        
        # Show current selection or prompt to select
        if st.session_state.current_selected_template is not None:
            selected_idx = st.session_state.current_selected_template
            
            # Return the full path to selected template
            selected_template_file = os.path.join(design_folder, design_files[selected_idx])
            return selected_template_file
        else:
            st.warning("⚠️ Please select a template above to continue")
            return None

    @staticmethod
    def _display_sidebar_history():
        """Display compact history in sidebar with scrollable container"""
        from utils import get_presentation_history, load_presentation_backup, clear_presentation_history, clear_current_session
        
        st.markdown("## 📚 History")
        
        history = get_presentation_history()
        
        if not history:
            st.info("No history available")
            return
        
        st.markdown(f"**All Presentations ({len(history)} total)**")
        
        # Create a scrollable container with fixed height
        with st.container():
            # Add custom CSS for scrollable container
            st.markdown("""
            <style>
            .scrollable-history {
                max-height: 400px;
                overflow-y: auto;
                padding-right: 10px;
            }
            .scrollable-history::-webkit-scrollbar {
                width: 8px;
            }
            .scrollable-history::-webkit-scrollbar-track {
                background: #f1f1f1;
                border-radius: 4px;
            }
            .scrollable-history::-webkit-scrollbar-thumb {
                background: #888;
                border-radius: 4px;
            }
            .scrollable-history::-webkit-scrollbar-thumb:hover {
                background: #555;
            }
            </style>
            """, unsafe_allow_html=True)
            
            # Start scrollable div
            st.markdown('<div class="scrollable-history">', unsafe_allow_html=True)
            
            # Show all presentations (most recent first)
            for i, backup in enumerate(reversed(history)):
                with st.expander(f"📊 {backup.get('slide_count', 0)} slides - {backup.get('timestamp', '')[:10]}"):
                    st.write(f"**Language:** {backup.get('language', 'Unknown')}")
                    
                    # Show preview of user input
                    user_input_preview = backup.get('user_input', '')[:50]
                    if len(backup.get('user_input', '')) > 50:
                        user_input_preview += "..."
                    st.write(f"**Topic:** {user_input_preview}")
                    
                    col1, col2 = st.columns(2)
                    with col1:
                        if st.button(f"🔄 Load", key=f"sidebar_load_{backup['id']}"):
                            load_presentation_backup(backup['id'])
                            st.rerun()
                    
                    with col2:
                        backup_json = json.dumps(backup, indent=2)
                        st.download_button(
                            "💾",
                            data=backup_json,
                            file_name=f"{backup['id']}.json",
                            mime="application/json",
                            key=f"sidebar_download_{backup['id']}"
                        )
            
            # End scrollable div
            st.markdown('</div>', unsafe_allow_html=True)
        
        # Management buttons
        if st.button("🗑️ Clear History", key="sidebar_clear_all", use_container_width=True):
            clear_presentation_history()
            clear_current_session()
            st.success("✅ Cleared!")
            st.rerun()

    @staticmethod
    def display_input_methods():
        """Display input method selection and handle user input"""
        input_method = st.radio(
            "Input method:",
            ["Text Input", "Example Topics"],
            horizontal=True
        )
        
        user_input = ""
        uploaded_file_info = ""
        
        if input_method == "Text Input":
            user_input, uploaded_file_info = UIComponents._handle_text_input_with_support()
        else:  # Example Topics
            user_input = UIComponents._handle_example_topics()

        # Checkbox to toggle Gemini search
        use_search = st.checkbox("🔍 Search with Gemini", value=True,
                                 help="Provide more context by searching the web with Gemini")

        return user_input, uploaded_file_info, use_search

    @staticmethod
    def _handle_text_input_with_support():
        """Handle text input method with optional supporting documents"""
        # Main text input
        user_text_input = st.text_area(
            "Enter your presentation topic or content:",
            placeholder="Enter the topic, content, or ideas you want to turn into a presentation...",
            height=100,
            help="Provide detailed information about what you want to present"
        )
        
        # Supporting documents section
        st.markdown("### 📎 Supporting Documents (Optional)")
        st.markdown("Upload files to provide additional context for your presentation:")
        
        use_supporting_docs = st.checkbox("Upload supporting documents", value=False)
        
        user_input = user_text_input
        uploaded_file_info = ""
        
        if use_supporting_docs:
            uploaded_file = st.file_uploader(
                "Choose a supporting document",
                type=SUPPORTED_FILE_TYPES,
                help=f"Supported formats: {', '.join([f.upper() for f in SUPPORTED_FILE_TYPES])}"
            )
            
            if uploaded_file is not None:
                # Store the uploaded file in session state for later processing
                st.session_state.uploaded_support_file = uploaded_file
                st.session_state.user_text_input = user_text_input
                uploaded_file_info = f"File ready for processing: {uploaded_file.name}"
                st.info(f"📁 File uploaded complete")
            else:
                # Clear session state if no file is uploaded
                if 'uploaded_support_file' in st.session_state:
                    del st.session_state.uploaded_support_file
                if 'user_text_input' in st.session_state:
                    del st.session_state.user_text_input
        else:
            # Clear session state if supporting docs is not checked
            if 'uploaded_support_file' in st.session_state:
                del st.session_state.uploaded_support_file
            if 'user_text_input' in st.session_state:
                del st.session_state.user_text_input
        
        return user_input, uploaded_file_info
    
    @staticmethod
    def process_supporting_file_if_present(user_input):
        """Process supporting file when generating presentation"""
        if 'uploaded_support_file' in st.session_state:
            from file_processor import FileProcessor
            
            uploaded_file = st.session_state.uploaded_support_file
            user_text_input = st.session_state.get('user_text_input', '')
            
            file_info = FileProcessor.get_file_info(uploaded_file)
            
            # Display processing message
            st.info(f"🔄 Processing supporting document: {file_info.name}")
            
            # Process the file
            with st.spinner(f"Extracting content from {file_info.extension} file..."):
                extracted_text = FileProcessor.process_file(uploaded_file)
            
            if extracted_text and not extracted_text.startswith("Error"):
                
                # Combine user input with extracted text
                if user_text_input.strip():
                    combined_input = f"{user_text_input}\n\n--- Additional Context from {file_info.name} ---\n{extracted_text}"
                else:
                    combined_input = extracted_text
                
                return combined_input
                
            elif extracted_text.startswith("Error"):
                st.error(extracted_text)
                return user_input, ""
        
        return user_input
    
    @staticmethod
    def _handle_example_topics():
        """Handle example topics selection"""
        return st.selectbox(
            "Choose an example topic:",
            options=EXAMPLE_TOPICS
        )
    
    @staticmethod
    def display_streaming_slide(slide: SlideContent, slide_number: int, container=None):
        """Display a single slide with streaming typewriter effect"""
        
        def _render_slide():
            # Display slide header
            st.markdown(f"### 📄 Slide {slide_number}: {slide.title}")
            
            # Display content with typewriter effect
            if slide.content:
                for item in slide.content:
                    if item and str(item).strip():
                        placeholder = st.empty()
                        displayed_text = ""
                        full_text = f"• {str(item).strip()}"
                        
                        for char in full_text:
                            displayed_text += char
                            placeholder.markdown(displayed_text)
                            time.sleep(0.01)  # Fast typewriter effect
            
            # Display visual description
            if hasattr(slide, 'visual_description') and slide.visual_description and slide.visual_description.strip():
                st.markdown(f"> 🎨 **Suggested Visual:** {slide.visual_description}")
            
            # Add separator
            st.markdown("---")
        
        if container:
            with container:
                _render_slide()
        else:
            _render_slide()

    @staticmethod
    def stream_and_display_presentation(agent, input_text: str, config):
        """Stream generation and display in real-time - backward compatibility"""
        # Create progress placeholder and container
        progress_placeholder = st.empty()
        slides_container = st.container()
        
        slides, presentation_json = UIComponents._stream_presentation(
            agent, input_text, config,
            slides_container=slides_container,
            progress_placeholder=progress_placeholder
        )
        
        # Clear progress and show final message
        if progress_placeholder:
            progress_placeholder.empty()
        
        return slides, presentation_json

    @staticmethod
    def _stream_presentation(agent, input_text: str, config, slides_container=None, 
                           json_placeholder=None, progress_placeholder=None):
        """Core streaming presentation logic"""
        buffer = ""
        slide_count = 0
        slides = []
        
        # Generate and process stream
        for chunk in agent.generate_presentation_stream(input_text, config):
            buffer += chunk
            
            # Try to extract complete JSON objects (one per line)
            lines = buffer.split('\n')
            
            # Process all complete lines except the last (which might be incomplete)
            for i in range(len(lines) - 1):
                line = lines[i].strip()
                if line and line.startswith('{') and line.endswith('}'):
                    slide = agent.parse_streaming_slide(line)
                    if slide:
                        slide_count += 1
                        slides.append(slide)
                        
                        # Update progress if provided
                        if progress_placeholder:
                            progress_placeholder.info(f"📝 Generated slide {slide_count}: {slide.title}")

                        # Display slide immediately if container provided
                        if slides_container:
                            UIComponents.display_streaming_slide(slide, slide_count, slides_container)
                        
                        # Update JSON if placeholder provided
                        if json_placeholder:
                            partial_json = UIComponents._create_presentation_json(slides, is_final=False)
                            json_placeholder.code(partial_json, language="json")
            
            # Keep only the last incomplete line in buffer
            buffer = lines[-1]

        # Process any remaining content in buffer
        if buffer.strip() and buffer.strip().startswith('{') and buffer.strip().endswith('}'):
            slide = agent.parse_streaming_slide(buffer.strip())
            if slide:
                slide_count += 1
                slides.append(slide)
                
                if progress_placeholder:
                    progress_placeholder.info(f"📝 Generated slide {slide_count}: {slide.title}")

                if slides_container:
                    UIComponents.display_streaming_slide(slide, slide_count, slides_container)
        
        # Create final JSON
        final_json = UIComponents._create_presentation_json(slides, is_final=True)
        if json_placeholder:
            json_placeholder.code(final_json, language="json")

        return slides, final_json

    @staticmethod
    def _create_presentation_json(slides, is_final=True):
        """Create JSON for presentation display (unified function)"""
        status = "Generated presentation" if is_final else "Generated presentation (generating...)"
        
        presentation_json = {
            "presentation": {
                "title": slides[0].title if slides else "Presentation",
                "description": f"{status} with {len(slides)} slides",
                "slides": []
            }
        }
        
        for idx, slide in enumerate(slides):
            presentation_json["presentation"]["slides"].append({
                "slide_number": idx + 1,
                "title": slide.title,
                "content": slide.content,
                "visual_description": slide.visual_description
            })
        
        return json.dumps(presentation_json, indent=2)

    @staticmethod
    def display_json_completion_options(presentation_json, backup_id):
        """Display completion options for JSON tab"""
        from utils import export_presentation_backup, clear_current_session
        from datetime import datetime
        
        col1, col2, col3 = st.columns(3)
        with col1:
            st.download_button(
                "💾 Download Json",
                data=presentation_json,
                file_name="presentation.json",
                mime="application/json",
                use_container_width=True,
                key="download_json_tab2"
            )
        
        with col2:
            backup_json = export_presentation_backup()
            st.download_button(
                "💾 Download Backup",
                data=backup_json,
                file_name=f"presentation_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json",
                mime="application/json",
                use_container_width=True,
                key="download_backup_tab2"
            )
        
        with col3:
            if st.button("🗑️ Clear Session", key="clear_session_json_tab2", type="secondary", use_container_width=True):
                clear_current_session()
                st.success("✅ Session cleared!")
                st.rerun()

    @staticmethod
    def display_footer():
        """Display application footer"""
        st.divider()
        st.markdown(
            """
            <div style='text-align: center; color: #666;'>
            AI Presentation Generator<br>
            <small>Supports: PDF, DOCX, DOC, Markdown, XMind files</small>
            </div>
            """,
            unsafe_allow_html=True
        )