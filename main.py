import json

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from dotenv import load_dotenv
load_dotenv()
from openai import OpenAI

client = OpenAI()

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

class ReferenceRequest(BaseModel):
    text: str
    rules: str | None = None

@app.post("/format-references")
async def format_references(req: ReferenceRequest):
    prompt = f"""
    The user provided the following reference list. 
    Convert them into structured JSON following the formatting rules described later.

    References:
    {req.text}
    
    Respond **ONLY** with valid JSON, with no surrounding text, code fences, or markdown. Do NOT wrap the JSON in triple-backticks. Do NOT add any explanatory text.

    Format output strictly as:
    {{
        "references": [
            {{
                "authors": "...",
                "title": "...",
                "journal": "*Journal name*",
                "year": "...",
                "volume": "...",
                "pages": "..."
            }},
            ...
        ]
    }}

    Apply the following formatting rules (if provided below).
    If not specified, use default formatting: 
    - Standardize author initials (e.g., Smith L.M.)
    - Italicize the journal name and year.

    Rules:
    {getattr(req, "rules", "default formatting")}
    """

    print(prompt)


    response = client.responses.create(
        model="gpt-4.1-mini",
        input=prompt
    )

    text_output = response.output_text.strip()
    print(text_output)

    try:
        parsed = json.loads(text_output)
    except json.JSONDecodeError:
        parsed = {"references": []}

    return parsed
