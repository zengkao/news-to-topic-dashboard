# News To Topic Dashboard

Local Flask dashboard for:

- matching Google News topic headlines to Taiwan stock names and industry themes
- collecting and categorizing MOPS major announcements

## Run

```bash
py -m pip install flask flask-cors pandas openpyxl requests beautifulsoup4 feedparser
py backend.py
```

Open `http://127.0.0.1:5000`.
