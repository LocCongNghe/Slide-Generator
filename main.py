import streamlit as st
from gemini_search import GeminiSearchAgent
from slide_generator import SlideGenerator

from config import UI_CONFIG
from ui_components import UIComponents
from utils import (
    create_presentation_config, 
    initialize_agent, 
    get_language_display_name,
    validate_input,
    display_results_tabs,
    clear_current_session,
    display_empty_input_message,
    initialize_session_state,
    save_presentation_backup,
    get_current_presentation
)
 

def main():
    """Main application function"""
    # Page configuration
    st.set_page_config(
        page_title=UI_CONFIG["page_title"],
        page_icon=UI_CONFIG["page_icon"],
        layout=UI_CONFIG["layout"],
        initial_sidebar_state=UI_CONFIG["initial_sidebar_state"]
    )
    
    # Initialize session state for backup functionality
    initialize_session_state()
    
    # Apply custom CSS
    UIComponents.apply_custom_css()
    
    # Display header
    UIComponents.display_header()
    
    # Check if there's a current presentation to display
    current_slides, current_presentation, current_config = get_current_presentation()
    
    # Display sidebar settings (template selection removed)
    slide_count, selected_language, _ = UIComponents.display_sidebar_settings()
    
    # Display input methods
    user_input, uploaded_file_info, use_search = UIComponents.display_input_methods()

    # Generate button
    generate_btn = st.button(
        "🚀 Generate Presentation",
        type="primary",
        use_container_width=True,
        disabled=not validate_input(user_input),
    )

    # Handle presentation generation
    if generate_btn and validate_input(user_input):
        # Clear any existing session before generating new presentation
        clear_current_session()
        
        try:
            # Process supporting file if present
            user_input = UIComponents.process_supporting_file_if_present(user_input)
            
            if use_search:
                st.info("Searching with Gemini...")
                agent_gemini = GeminiSearchAgent()
                user_input = agent_gemini.search(user_input)
            else:
                st.info("Using input directly without search.")

            # Initialize agent
            with st.spinner("🤖 Initializing AI agent..."):

                agent = initialize_agent()
            
            # Create configuration (using default temperature and max_tokens from config)
            config = create_presentation_config(slide_count, selected_language)
            
            # Generate presentation
            language_display = get_language_display_name(selected_language)
            slide_count_text = f"{slide_count}-slide " if slide_count else ""
            
            st.info(f"🎯 Generating {slide_count_text} in {language_display} presentation...")
            
            # Create tabs FIRST, before generation
            tab1, tab2 = st.tabs(["🎴 Slide Cards", "📄 Raw Json"])
            
            # Initialize containers for both tabs
            with tab1:
                # Generate and display slides in tab 1
                slides, presentation = UIComponents.stream_and_display_presentation(agent, user_input, config)
                if slides:
                    # Save to session state
                    st.session_state.generated_slides = slides
                    st.session_state.generated_presentation = presentation
                    st.session_state.generation_config = config
                    st.session_state.generation_input = user_input
                    st.session_state.generation_file_info = uploaded_file_info
                    
                    # Save backup
                    backup_id = save_presentation_backup(
                        slides=slides,
                        presentation_json=presentation,
                        config=config,
                        user_input=user_input,
                        uploaded_file_info=uploaded_file_info
                    )
                    
                    # Add completion options for slide cards tab
                    selected_template_file = UIComponents.display_template_selection()
                    st.divider()
                    
                    # PowerPoint generation and clear session options
                    
                    col1, col2 = st.columns(2)
                    with col1:
                        # Only enable PowerPoint generation if template is selected
                        pptx_disabled = selected_template_file is None
                        pptx_button_text = "🚀 Generate PowerPoint" if not pptx_disabled else "⚠️ Select Template First"
                        
                        if st.button(pptx_button_text, 
                                   type="primary" if not pptx_disabled else "secondary", 
                                   use_container_width=True, 
                                   key="pptx_new_generation",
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
                                        use_container_width=True,
                                        key="download_pptx_new_generation"
                                    )
                                    st.success("✅ PowerPoint generated successfully!")
                            except Exception as pptx_error:
                                st.error(f"Error generating PowerPoint: {pptx_error}")
                    
                    with col2:
                        if st.button("🗑️ Clear Session", type="secondary", use_container_width=True, key="clear_new_generation"):
                            clear_current_session()
                            st.success("✅ Session cleared!")
                            st.rerun()
                else:
                    st.error("❌ No slides were generated")   

            # Display JSON tab content after backup is created
            with tab2:
                st.markdown("### 📄 Raw Json")
                if uploaded_file_info:
                    st.info(f"📁 {uploaded_file_info}")
                
                # Display the final JSON
                st.code(presentation, language="json")
                
                # Display JSON completion options
                UIComponents.display_json_completion_options(presentation, backup_id)

        except Exception as e:
            st.error(f"❌ An error occurred: {str(e)}")
    
    
    # Always check for existing slides to display (from current session or backup)
    if not generate_btn:
        # Check session state first
        if hasattr(st.session_state, 'generated_slides') and st.session_state.generated_slides:
            # Check if this was just generated to avoid duplication
            just_generated = getattr(st.session_state, 'just_generated', False)
            
            # Only show the presentation view if it wasn't just generated
            if not just_generated:
                # Display from session state (recently generated)
                slides_to_display = st.session_state.generated_slides
                presentation_to_display = st.session_state.generated_presentation
                config_to_display = st.session_state.generation_config
                language_display = get_language_display_name(config_to_display.language)
                file_info = st.session_state.generation_file_info or ""
                
                st.info("📊 Current presentation (click Generate to create new)")
                display_results_tabs(
                    slides_to_display, 
                    presentation_to_display, 
                    file_info,
                    language_display, 
                    selected_template_file=None,  
                    just_generated=False  
                )
            

            if just_generated:
                st.session_state.just_generated = False
                
        else:
            # Check backup
            current_slides, current_presentation, current_config = get_current_presentation()
            
            if current_slides:
                language_display = get_language_display_name(current_config.language if current_config else "English")
                file_info = st.session_state.current_presentation.get('uploaded_file_info', '') if st.session_state.current_presentation else ""
                
                st.info("📊 Displaying presentation from backup. Generate new or load from history.")
                display_results_tabs(
                    current_slides, 
                    current_presentation, 
                    file_info,
                    language_display, 
                    selected_template_file=None,  
                    just_generated=False  
                )
            elif not validate_input(user_input):
            
                display_empty_input_message()
    
  
    UIComponents.display_footer()

if __name__ == "__main__":
    main()