# Project Studio

An AI-powered document and presentation generator using Gemini Flash 2.5 and FastAPI.

## Setup

1. Clone the repo.
2. Install dependencies: `pip install -r requirements.txt`
3. Create a `.env` file in the root directory with the following:
   
   ```
   API_KEY=your_gemini_api_key_here
   SECRET_KEY=your_random_secret_string
   ALGORITHM=HS256
   ```
5. Run the app: `uvicorn main:app --reload`
