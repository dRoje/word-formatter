# 1. Create & activate venv
```
python3 -m venv .venv
source .venv/bin/activate
```

# 2. Install deps
```bash
pip install -r requirements.txt
```

# 3. Set your API key

Create a .env file in the project root:
```
OPENAI_API_KEY=sk-...
```

Or export it directly:
```bash
export OPENAI_API_KEY=sk-...
```

# 4. Run the local API
```bash
uvicorn api.main:app --reload
```

# 5. Expose it to Word (via localtunnel)
```bash
lt --port 8000
```