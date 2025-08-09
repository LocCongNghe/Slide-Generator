import streamlit as st
import json
from datetime import datetime
from typing import Tuple, List, Dict, Any

from models import PresentationConfig, SlideContent
from presentation_agent import PresentationAgent
from config import LANGUAGE_OPTIONS, API_CONFIG, MODEL_CONFIG
from slide_generator import SlideGenerator
from ui_components import UIComponents

def create_presentation_config(slide_count, selected_language) -> PresentationConfig:
    """Create a PresentationConfig object from UI inputs"""
    return PresentationConfig(
        slide_count=slide_count,
        language=selected_language,
        temperature=MODEL_CONFIG["temperature"],  # Use default from config
        max_tokens=MODEL_CONFIG["max_tokens"]     # Use default from config
    )


def initialize_agent() -> PresentationAgent:
    """Initialize the presentation agent"""
    return PresentationAgent(
        base_url=API_CONFIG["base_url"],
        api_key=API_CONFIG["api_key"],
        app_code=API_CONFIG["app_code"]
    )


def get_language_display_name(language_key: str) -> str:
    """Get the display name for a language"""
    return LANGUAGE_OPTIONS.get(language_key, language_key)


def validate_input(user_input: str) -> bool:
    """Validate user input"""
    return bool(user_input and user_input.strip())


def initialize_session_state():
    """Initialize session state for presentation backup"""
    if 'presentation_history' not in st.session_state:
        st.session_state.presentation_history = []
    if 'current_presentation' not in st.session_state:
        st.session_state.current_presentation = None
    if 'current_slides' not in st.session_state:
        st.session_state.current_slides = None
    if 'current_config' not in st.session_state:
        st.session_state.current_config = None
    if 'just_generated' not in st.session_state:
        st.session_state.just_generated = False
    # Note: No longer initializing template selection - user must choose each time


def save_presentation_backup(slides: List[SlideContent], presentation_json: str, 
                           config: PresentationConfig, user_input: str, 
                           uploaded_file_info: str = "") -> str:
    """
    Save presentation data to session state backup
    
    Args:
        slides: List of SlideContent objects
        presentation_json: Raw JSON string from AI
        config: PresentationConfig used for generation
        user_input: Original user input
        uploaded_file_info: File upload information
        
    Returns:
        str: Backup ID for reference
    """
    initialize_session_state()
    
    # Create backup entry
    backup_id = f"backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    
    backup_entry = {
        'id': backup_id,
        'timestamp': datetime.now().isoformat(),
        'slides': [slide.__dict__ for slide in slides],  # Convert to dict for JSON serialization
        'presentation_json': presentation_json,
        'config': config.__dict__,
        'user_input': user_input,
        'uploaded_file_info': uploaded_file_info,
        'slide_count': len(slides),
        'language': config.language
    }
    
    # Add to history (keep last 10 presentations)
    st.session_state.presentation_history.append(backup_entry)
    if len(st.session_state.presentation_history) > 10:
        st.session_state.presentation_history.pop(0)
    
    # Set as current presentation
    st.session_state.current_presentation = backup_entry
    st.session_state.current_slides = slides
    st.session_state.current_config = config
    st.session_state.just_generated = True  # Mark as just generated
    
    return backup_id


def load_presentation_backup(backup_id: str) -> Tuple[List[SlideContent], str, PresentationConfig]:
    """
    Load presentation from backup by ID
    
    Args:
        backup_id: The backup ID to load
        
    Returns:
        Tuple of (slides, presentation_json, config)
    """
    initialize_session_state()
    
    for backup in st.session_state.presentation_history:
        if backup['id'] == backup_id:
            # Reconstruct SlideContent objects
            slides = [SlideContent(**slide_data) for slide_data in backup['slides']]
            presentation_json = backup['presentation_json']
            config = PresentationConfig(**backup['config'])
            
            # Clear any existing generated slides to force display from backup
            if hasattr(st.session_state, 'generated_slides'):
                del st.session_state.generated_slides
            if hasattr(st.session_state, 'generated_presentation'):
                del st.session_state.generated_presentation
            if hasattr(st.session_state, 'generation_config'):
                del st.session_state.generation_config
            if hasattr(st.session_state, 'generation_input'):
                del st.session_state.generation_input
            if hasattr(st.session_state, 'generation_file_info'):
                del st.session_state.generation_file_info
            
            # Update current presentation
            st.session_state.current_slides = slides
            st.session_state.current_presentation = backup
            st.session_state.current_config = config
            st.session_state.just_generated = False  # Mark as loaded from backup
            
            return slides, presentation_json, config
    
    return [], "", PresentationConfig()


def get_current_presentation() -> Tuple[List[SlideContent], str, PresentationConfig]:
    """
    Get the current presentation from session state
    
    Returns:
        Tuple of (slides, presentation_json, config) or empty values if none
    """
    initialize_session_state()
    
    if st.session_state.current_presentation:
        backup = st.session_state.current_presentation
        slides = [SlideContent(**slide_data) for slide_data in backup['slides']]
        presentation_json = backup['presentation_json']
        config = PresentationConfig(**backup['config'])
        st.session_state.just_generated = False  # Mark as existing presentation
        return slides, presentation_json, config
    
    return [], "", PresentationConfig()


def get_presentation_history() -> List[Dict[str, Any]]:
    """
    Get presentation history from session state
    
    Returns:
        List of backup entries
    """
    initialize_session_state()
    return st.session_state.presentation_history.copy()


def clear_presentation_history():
    """Clear all presentation history"""
    st.session_state.presentation_history = []
    st.session_state.current_presentation = None
    st.session_state.current_slides = None
    st.session_state.current_config = None
    st.session_state.just_generated = False
    
    # Clear generated slides from main.py session state
    if hasattr(st.session_state, 'generated_slides'):
        del st.session_state.generated_slides
    if hasattr(st.session_state, 'generated_presentation'):
        del st.session_state.generated_presentation
    if hasattr(st.session_state, 'generation_config'):
        del st.session_state.generation_config
    if hasattr(st.session_state, 'generation_input'):
        del st.session_state.generation_input
    if hasattr(st.session_state, 'generation_file_info'):
        del st.session_state.generation_file_info


def clear_current_session():
    """Clear only the current presentation session - FIXED"""
    # Clear backup system variables
    st.session_state.current_presentation = None
    st.session_state.current_slides = None
    st.session_state.current_config = None
    st.session_state.just_generated = False
    
    # Clear template selection - force user to choose each time
    if 'current_selected_template' in st.session_state:
        del st.session_state.current_selected_template
    if 'selected_template_idx' in st.session_state:
        del st.session_state.selected_template_idx
    
    # Clear generated slides from main.py session state - THIS WAS MISSING
    if hasattr(st.session_state, 'generated_slides'):
        del st.session_state.generated_slides
    if hasattr(st.session_state, 'generated_presentation'):
        del st.session_state.generated_presentation
    if hasattr(st.session_state, 'generation_config'):
        del st.session_state.generation_config
    if hasattr(st.session_state, 'generation_input'):
        del st.session_state.generation_input
    if hasattr(st.session_state, 'generation_file_info'):
        del st.session_state.generation_file_info


def export_presentation_backup(backup_id: str = None) -> str:
    """
    Export presentation backup as JSON string
    
    Args:
        backup_id: Specific backup to export, or None for current
        
    Returns:
        JSON string of the backup
    """
    initialize_session_state()
    
    if backup_id:
        for backup in st.session_state.presentation_history:
            if backup['id'] == backup_id:
                return json.dumps(backup, indent=2)
    elif st.session_state.current_presentation:
        return json.dumps(st.session_state.current_presentation, indent=2)
    
    return "{}"


def display_static_slide_cards(slides: List[SlideContent]):
    """Display slides in static markdown format (matching streaming style)"""
    if not slides:
        st.warning("⚠️ No slides to display")
        return

    for idx, slide in enumerate(slides, 1):
        # Slide title
        st.markdown(f"### 📄 Slide {idx}: {slide.title}")

        # Display content as bullet points
        if slide.content:
            for item in slide.content:
                if item and str(item).strip():
                    st.markdown(f"• {str(item).strip()}")

        # Visual description
        if hasattr(slide, 'visual_description') and slide.visual_description.strip():
            st.markdown(f"> 🎨 **Suggested Visual:** {slide.visual_description.strip()}")

        # Separator
        if idx < len(slides):
            st.markdown("---")


def display_results_tabs(slides, presentation, uploaded_file_info, language_display, selected_template_file=None, just_generated=False):
    """Display results in tabs format - UPDATED for existing presentations only"""
    # Initialize session state
    initialize_session_state()
    
    # This function is now only used for existing/loaded presentations (not just generated)
    # Show full tabs for existing/loaded presentations
    tab1, tab2 = st.tabs(["🎴 Slide Cards", "📄 Raw Json"])
    
    with tab1:
        if uploaded_file_info:
            st.info(f"📁 {uploaded_file_info}")
        
        if slides:
            st.success(f"✅ Generated {len(slides)} slides successfully in {language_display}!")
            
            # Display backup status
            if st.session_state.current_presentation:
                backup_id = st.session_state.current_presentation['id']
                st.info(f"💾 Presentation backed up as: {backup_id}")
            
            # Display slides using static cards (no typewriter effect)
            display_static_slide_cards(slides)
            
            # Template selection for existing presentations
            st.divider()
            selected_template_file = UIComponents.display_template_selection()
            st.divider()
            
            # Download and clear options
            col1, col2 = st.columns(2)
            with col1:
                # Only enable PowerPoint generation if template is selected
                pptx_disabled = selected_template_file is None
                pptx_button_text = "🚀 Generate PowerPoint" if not pptx_disabled else "⚠️ Select Template First"
                
                if st.button(pptx_button_text, 
                           type="primary" if not pptx_disabled else "secondary", 
                           use_container_width=True,
                           disabled=pptx_disabled):
                    try:
                        with st.spinner("📊 Creating PowerPoint presentation..."):
                            slide_generator = SlideGenerator()
                            pptx_bytes = slide_generator.create_presentation(slides, template_path=selected_template_file)
                            
                            st.download_button(
                                "💾 Download PowerPoint (.pptx)",
                                data=pptx_bytes,
                                file_name="presentation.pptx",
                                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                use_container_width=True
                            )
                            st.success("✅ PowerPoint generated successfully!")
                    except Exception as pptx_error:
                        st.error(f"Error generating PowerPoint: {pptx_error}")
            
            with col2:
                if st.button("🗑️ Clear Session", type="secondary", use_container_width=True):
                    clear_current_session()
                    st.success("✅ Session cleared!")
                    st.rerun()
        else:
            st.warning("⚠️ No slides were generated. Please try again.")

    with tab2:
        st.markdown("### 📄 Raw Json")
        if uploaded_file_info:
            st.info(f"📁 {uploaded_file_info}")
        
        st.code(presentation, language="json")

        col1, col2, col3 = st.columns(3)
        with col1:
            st.download_button(
                "💾 Download Json",
                data=presentation,
                file_name="presentation.json",
                mime="application/json",
                use_container_width=True
            )
        
        with col2:
            backup_json = export_presentation_backup()
            st.download_button(
                "💾 Download Backup",
                data=backup_json,
                file_name=f"presentation_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json",
                mime="application/json",
                use_container_width=True
            )
        
        with col3:
            if st.button("🗑️ Clear Session", key="clear_session_json", type="secondary", use_container_width=True):
                clear_current_session()
                st.success("✅ Session cleared!")
                st.rerun()

def handle_generation_error(error: str):
    """Handle presentation generation errors"""
    st.error(f"❌ {error}")

def display_empty_input_message():
    """Display message when no input is provided"""
    st.info("👆 Enter some content, upload a file, or choose an example topic and click 'Generate Presentation' to get started!")