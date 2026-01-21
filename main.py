# main.py
"""
FastAPI application entry point for Cloud Run deployment.
"""

import os
import uvicorn
from fastapi import FastAPI
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse
from google.adk.cli.fast_api import get_fast_api_app

# Configuration
AGENT_DIR = os.path.dirname(os.path.abspath(__file__))
SESSION_SERVICE_URI = "sqlite+aiosqlite:///./sessions.db"
ALLOWED_ORIGINS = ["*"]  # Configure appropriately for production
SERVE_WEB_INTERFACE = True
OUTPUT_DIR = "./output"

# Ensure output directory exists
os.makedirs(OUTPUT_DIR, exist_ok=True)

# Get the ADK FastAPI app
app: FastAPI = get_fast_api_app(
    agents_dir=AGENT_DIR,
    session_service_uri=SESSION_SERVICE_URI,
    allow_origins=ALLOWED_ORIGINS,
    web=SERVE_WEB_INTERFACE,
)

# Mount the output directory for file downloads
app.mount("/downloads", StaticFiles(directory=OUTPUT_DIR), name="downloads")


@app.get("/health")
async def health_check():
    """Health check endpoint."""
    return {"status": "healthy", "agent": "presentation_generator"}


@app.get("/download/{filename}")
async def download_file(filename: str):
    """Download a generated presentation file."""
    file_path = os.path.join(OUTPUT_DIR, filename)
    if os.path.exists(file_path):
        return FileResponse(
            path=file_path,
            filename=filename,
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
    return {"error": "File not found"}


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    uvicorn.run(app, host="0.0.0.0", port=port)
