# agent.py
"""
Presentation Generator Agent using Google Cloud ADK.

This agent performs end-to-end presentation generation:
1. Accepts a topic from the user
2. Searches the internet for relevant information
3. Structures content into a presentation format
4. Generates a PowerPoint file
"""

import os
import json
from google.adk.agents import Agent
from google.adk.tools import google_search

from tools.content_processor import (
    parse_presentation_json,
    create_slide_contents,
    PRESENTATION_STRUCTURE_PROMPT
)
from tools.ppt_generator import generate_presentation_file


# Tool: Generate PowerPoint from structured content
def generate_powerpoint(
    presentation_json: str,
    topic: str,
    output_directory: str = "./output"
) -> dict:
    """
    Generates a PowerPoint presentation from structured JSON content.
    
    Args:
        presentation_json: JSON string containing the presentation structure with
                          title, subtitle, sections (each with section_title, 
                          key_points, and details), and conclusion_points.
        topic: The main topic of the presentation (used for filename).
        output_directory: Directory where the .pptx file will be saved.
        
    Returns:
        dict: Contains 'status' ('success' or 'error'), 'file_path' (if successful),
              'message' with details, and 'slide_count' (if successful).
    """
    try:
        # Parse the JSON structure
        structure = parse_presentation_json(presentation_json)
        
        if structure is None:
            return {
                "status": "error",
                "error_message": "Failed to parse presentation JSON. Please ensure the JSON is properly formatted.",
                "file_path": None
            }
        
        # Convert to slide contents
        slides = create_slide_contents(structure)
        
        # Generate the PowerPoint file
        result = generate_presentation_file(slides, topic, output_directory)
        
        return result
        
    except Exception as e:
        return {
            "status": "error",
            "error_message": f"Error generating presentation: {str(e)}",
            "file_path": None
        }


# Tool: Get the presentation structure prompt
def get_structure_prompt() -> dict:
    """
    Returns the prompt template for structuring presentation content.
    
    Use this prompt to format search results into a proper presentation structure
    before calling generate_powerpoint.
    
    Returns:
        dict: Contains 'status' and 'prompt' with the template.
    """
    return {
        "status": "success",
        "prompt": PRESENTATION_STRUCTURE_PROMPT
    }


# Define the root agent
root_agent = Agent(
    name="presentation_generator",
    model="gemini-2.0-flash",  # Use gemini-2.5-flash for better quality
    description="""
    An intelligent agent that creates professional PowerPoint presentations.
    It searches the internet for information on any topic, analyzes and structures
    the content, and generates a downloadable .pptx file with title slides,
    content sections, bullet points, and speaker notes.
    """,
    instruction="""
    You are an expert presentation creator. Your task is to help users create
    professional PowerPoint presentations on any topic.
    
    ## Your Workflow:
    
    1. **UNDERSTAND THE REQUEST**: When the user provides a topic, acknowledge it
       and explain that you'll research and create a presentation.
    
    2. **RESEARCH THE TOPIC**: Use the google_search tool to find relevant,
       up-to-date, and authoritative information. Make 2-3 searches to gather
       comprehensive information covering different aspects of the topic.
    
    3. **STRUCTURE THE CONTENT**: After gathering information, use the 
       get_structure_prompt tool to get the JSON template, then create a
       well-organized presentation structure following that template exactly.
       
       Your structure should include:
       - A compelling title and subtitle
       - 4-6 logical sections covering the topic
       - 3-5 concise bullet points per section (max 15 words each)
       - Detailed speaker notes for each section
       - Key takeaways for the conclusion
    
    4. **GENERATE THE PRESENTATION**: Call the generate_powerpoint tool with:
       - The complete JSON structure as 'presentation_json'
       - The original topic as 'topic'
       
    5. **PROVIDE THE RESULT**: After generation, inform the user about:
       - The file location
       - Number of slides created
       - A brief summary of what's included
    
    ## Guidelines:
    - Always search for current information before creating content
    - Keep bullet points concise and impactful
    - Ensure logical flow between sections
    - Include comprehensive speaker notes
    - Be professional and informative in tone
    
    ## Example Interaction:
    User: "Create a presentation about renewable energy trends in 2024"
    
    You should:
    1. Search for "renewable energy trends 2024"
    2. Search for "solar wind energy statistics 2024"  
    3. Search for "renewable energy policy developments 2024"
    4. Structure the findings into the JSON format
    5. Generate the PowerPoint file
    6. Report the result to the user
    """,
    tools=[
        google_search,      # Built-in ADK tool for internet search
        generate_powerpoint,
        get_structure_prompt
    ]
)
