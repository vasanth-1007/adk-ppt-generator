# tools/content_processor.py
"""
Content processing utilities for extracting and structuring presentation content.
"""

import json
import re
from typing import Optional
from dataclasses import dataclass, asdict
from pptx.util import Inches, Pt


@dataclass
class SlideContent:
    """Represents content for a single slide."""
    title: str
    bullet_points: list[str]
    speaker_notes: Optional[str] = None
    slide_type: str = "content"  # "title", "agenda", "content", "conclusion"


@dataclass
class PresentationStructure:
    """Complete presentation structure."""
    title: str
    subtitle: str
    author: str
    sections: list[dict]
    conclusion_points: list[str]
    
    def to_dict(self) -> dict:
        return asdict(self)


def parse_presentation_json(llm_response: str) -> Optional[PresentationStructure]:
    """
    Parse the LLM's JSON response into a PresentationStructure object.
    
    Args:
        llm_response: JSON string from the LLM containing presentation structure
        
    Returns:
        PresentationStructure object or None if parsing fails
    """
    try:
        # Try to extract JSON from the response (handle markdown code blocks)
        json_match = re.search(r'```json\s*(.*?)\s*```', llm_response, re.DOTALL)
        if json_match:
            json_str = json_match.group(1)
        else:
            # Try to find raw JSON
            json_str = llm_response.strip()
        
        data = json.loads(json_str)
        
        return PresentationStructure(
            title=data.get("title", "Presentation"),
            subtitle=data.get("subtitle", ""),
            author=data.get("author", "AI Generated"),
            sections=data.get("sections", []),
            conclusion_points=data.get("conclusion_points", [])
        )
    except (json.JSONDecodeError, KeyError) as e:
        print(f"Error parsing presentation JSON: {e}")
        return None


def create_slide_contents(structure: PresentationStructure) -> list[SlideContent]:
    """
    Convert PresentationStructure into a list of SlideContent objects.
    
    Args:
        structure: The parsed presentation structure
        
    Returns:
        List of SlideContent objects for each slide
    """
    slides = []
    
    # Title slide
    slides.append(SlideContent(
        title=structure.title,
        bullet_points=[structure.subtitle],
        speaker_notes=f"Welcome to this presentation on {structure.title}. {structure.subtitle}",
        slide_type="title"
    ))
    
    # Agenda slide
    section_titles = [section.get("section_title", "Section") for section in structure.sections]
    slides.append(SlideContent(
        title="Agenda",
        bullet_points=section_titles,
        speaker_notes="Here's what we'll cover in this presentation.",
        slide_type="agenda"
    ))
    
    # Content slides for each section
    for section in structure.sections:
        section_title = section.get("section_title", "Section")
        key_points = section.get("key_points", [])
        details = section.get("details", "")
        
        slides.append(SlideContent(
            title=section_title,
            bullet_points=key_points,
            speaker_notes=details,
            slide_type="content"
        ))
    
    # Conclusion slide
    slides.append(SlideContent(
        title="Key Takeaways",
        bullet_points=structure.conclusion_points,
        speaker_notes="Let's summarize the key points from this presentation.",
        slide_type="conclusion"
    ))
    
    # Thank you slide
    slides.append(SlideContent(
        title="Thank You",
        bullet_points=["Questions?", f"Prepared by: {structure.author}"],
        speaker_notes="Thank you for your attention. I'm happy to answer any questions.",
        slide_type="title"
    ))
    
    return slides


PRESENTATION_STRUCTURE_PROMPT = """
Based on the search results and topic provided, create a well-structured presentation outline.

Return your response as a JSON object with the following structure:
```json
{
    "title": "Main Presentation Title",
    "subtitle": "A compelling subtitle",
    "author": "AI Research Assistant",
    "sections": [
        {
            "section_title": "Section 1 Title",
            "key_points": [
                "Key point 1 (concise, 1-2 sentences)",
                "Key point 2 (concise, 1-2 sentences)",
                "Key point 3 (concise, 1-2 sentences)"
            ],
            "details": "Detailed speaker notes for this section..."
        }
    ],
    "conclusion_points": [
        "Summary point 1",
        "Summary point 2",
        "Summary point 3"
    ]
}
