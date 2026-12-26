# Ai_StudyPlanner
AI Study Planner Pro: a Streamlit app to plan and track study sessions, with a Pomodoro timer, analytics dashboard and Gemini-powered AI assistant for timetables, quizzes and flashcards.

## Features

- Login and registration
- Subject tracker with priority, category and target dates
- Pomodoro focus timer and daily streak
- AI assistant: chat, timetables, quizzes and flashcards
- Analytics charts and CSV export
- Dark and light themes

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Gemini API key

Create a key at https://aistudio.google.com/apikey and enter it inside the app,
or save it in `.streamlit/secrets.toml` (this file is ignored by Git):

```toml
GEMINI_API_KEY = "your-key-here"
```

## Note

This is a learning project. Data is stored in local Excel files and passwords are
saved as plain text, so do not use a real password.
