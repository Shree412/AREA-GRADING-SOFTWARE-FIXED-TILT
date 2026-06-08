v47 speed update:
- Keeps support for 100000 piers.
- Stores large metadata in sidecar JSON instead of Excel hidden sheet for much faster save.
- Reduces stabilization loop counts to avoid extremely long generation.
- Background progress page retained.
- Use gunicorn --workers 1 --threads 2 --timeout 900 -b 0.0.0.0:5000 app:app
