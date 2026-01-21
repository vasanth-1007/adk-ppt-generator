import os
import uuid
from datetime import datetime
from typing import Optional
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RgbColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

from .content_processor import SlideContent


class PresentationTheme:
    """Defines colors and fonts for the presentation."""
    
    def __init__(
        self,
        primary_color: tuple = (41, 128, 185),      # Blue
        secondary_color: tuple = (44, 62, 80),       # Dark gray
        accent_color: tuple = (231, 76, 60),         # Red
        background_color: tuple = (255, 255, 255),   # White
        title_font: str = "Arial",
        body_font: str = "Arial"
    ):
        self.primary_color = RgbColor(*primary_color)
        self.secondary_color = RgbColor(*secondary_color)
        self.accent_color = RgbColor(*accent_color)
        self.background_color = RgbColor(*background_color)
        self.title_font = title_font
        self.body_font = body_font


class PowerPointGenerator:
    """Generates PowerPoint presentations from structured content."""
    
    def __init__(self, theme: Optional[PresentationTheme] = None):
        self.theme = theme or PresentationTheme()
        self.prs = Presentation()
        self.prs.slide_width = Inches(13.333)  # 16:9 aspect ratio
        self.prs.slide_height = Inches(7.5)
    
    def _add_title_slide(self, slide_content: SlideContent) -> None:
        """Add a title slide."""
        blank_layout = self.prs.slide_layouts[6]  # Blank layout
        slide = self.prs.slides.add_slide(blank_layout)
        
        # Add background shape
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0), Inches(0),
            self.prs.slide_width, self.prs.slide_height
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = self.theme.primary_color
        shape.line.fill.background()
        
        # Add title
        title_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(2.5),
            Inches(12.333), Inches(1.5)
        )
        title_frame = title_box.text_frame
        title_para = title_frame.paragraphs[0]
        title_para.text = slide_content.title
        title_para.font.size = Pt(44)
        title_para.font.bold = True
        title_para.font.color.rgb = RgbColor(255, 255, 255)
        title_para.font.name = self.theme.title_font
        title_para.alignment = PP_ALIGN.CENTER
        
        # Add subtitle
        if slide_content.bullet_points:
            subtitle_box = slide.shapes.add_textbox(
                Inches(0.5), Inches(4.2),
                Inches(12.333), Inches(1)
            )
            subtitle_frame = subtitle_box.text_frame
            subtitle_para = subtitle_frame.paragraphs[0]
            subtitle_para.text = slide_content.bullet_points[0]
            subtitle_para.font.size = Pt(24)
            subtitle_para.font.color.rgb = RgbColor(255, 255, 255)
            subtitle_para.font.name = self.theme.body_font
            subtitle_para.alignment = PP_ALIGN.CENTER
        
        # Add speaker notes
        if slide_content.speaker_notes:
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = slide_content.speaker_notes
    
    def _add_content_slide(self, slide_content: SlideContent) -> None:
        """Add a content slide with bullet points."""
        blank_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(blank_layout)
        
        # Add header bar
        header = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0), Inches(0),
            self.prs.slide_width, Inches(1.2)
        )
        header.fill.solid()
        header.fill.fore_color.rgb = self.theme.primary_color
        header.line.fill.background()
        
        # Add title
        title_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(0.3),
            Inches(12.333), Inches(0.8)
        )
        title_frame = title_box.text_frame
        title_para = title_frame.paragraphs[0]
        title_para.text = slide_content.title
        title_para.font.size = Pt(32)
        title_para.font.bold = True
        title_para.font.color.rgb = RgbColor(255, 255, 255)
        title_para.font.name = self.theme.title_font
        
        # Add bullet points
        content_box = slide.shapes.add_textbox(
            Inches(0.75), Inches(1.6),
            Inches(11.833), Inches(5.5)
        )
        content_frame = content_box.text_frame
        content_frame.word_wrap = True
        
        for i, point in enumerate(slide_content.bullet_points):
            if i == 0:
                para = content_frame.paragraphs[0]
            else:
                para = content_frame.add_paragraph()
            
            para.text = f"• {point}"
            para.font.size = Pt(20)
            para.font.color.rgb = self.theme.secondary_color
            para.font.name = self.theme.body_font
            para.space_after = Pt(14)
            para.level = 0
        
        # Add speaker notes
        if slide_content.speaker_notes:
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = slide_content.speaker_notes
    
    def _add_agenda_slide(self, slide_content: SlideContent) -> None:
        """Add an agenda slide."""
        self._add_content_slide(slide_content)
    
    def _add_conclusion_slide(self, slide_content: SlideContent) -> None:
        """Add a conclusion slide."""
        self._add_content_slide(slide_content)
    
    def generate(self, slides: list[SlideContent], output_path: str) -> str:
        """
        Generate the PowerPoint presentation.
        
        Args:
            slides: List of SlideContent objects
            output_path: Path to save the .pptx file
            
        Returns:
            Path to the generated file
        """
        for slide_content in slides:
            if slide_content.slide_type == "title":
                self._add_title_slide(slide_content)
            elif slide_content.slide_type == "agenda":
                self._add_agenda_slide(slide_content)
            elif slide_content.slide_type == "conclusion":
                self._add_conclusion_slide(slide_content)
            else:
                self._add_content_slide(slide_content)
        
        # Ensure output directory exists
        os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else ".", exist_ok=True)
        
        self.prs.save(output_path)
        return output_path


def generate_presentation_file(
    slides: list[SlideContent],
    topic: str,
    output_dir: str = "./output"
) -> dict:
    """
    Generate a PowerPoint file from slide contents.
    
    Args:
        slides: List of SlideContent objects
        topic: The presentation topic (used for filename)
        output_dir: Directory to save the file
        
    Returns:
        Dictionary with status and file path
    """
    try:
        # Create safe filename
        safe_topic = "".join(c if c.isalnum() or c in (' ', '-', '_') else '_' for c in topic)
        safe_topic = safe_topic[:50]  # Limit length
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{safe_topic}_{timestamp}.pptx"
        output_path = os.path.join(output_dir, filename)
        
        # Generate presentation
        generator = PowerPointGenerator()
        final_path = generator.generate(slides, output_path)
        
        return {
            "status": "success",
            "file_path": final_path,
            "message": f"Presentation generated successfully: {filename}",
            "slide_count": len(slides)
        }
    except Exception as e:
        return {
            "status": "error",
            "error_message": str(e),
            "file_path": None
        }
