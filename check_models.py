"""Lists the Gemini models your API key can actually use."""
import os

from dotenv import load_dotenv
from google import genai

load_dotenv()
client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))
for m in client.models.list():
    if "generateContent" in (getattr(m, "supported_actions", None) or []):
        print(m.name.replace("models/", ""))