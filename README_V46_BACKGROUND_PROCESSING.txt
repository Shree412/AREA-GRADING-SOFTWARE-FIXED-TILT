v46 Update:
- Excel generation now runs in a background thread.
- The POST request returns immediately to a progress page.
- Prevents browser/gateway connection interruption during heavy files.
- Use one Gunicorn worker for the in-memory job tracker:
  gunicorn --workers 1 --threads 2 --timeout 600 -b 0.0.0.0:5000 app:app
- For systemd ExecStart, use the same command with the full venv gunicorn path.
