Area Grading Software v48
- Adds live percentage progress and current stage while Excel is generating.
- Keeps background generation from v46/v47.
- Supports up to 100000 piers.
- Uses real stage checkpoints: input, tables, PDF row breaks, Step-1, Step-2, Step-3, final sheet, graphs, save.
- Recommended Gunicorn:
  gunicorn --workers 1 --threads 2 --timeout 1200 -b 0.0.0.0:5000 app:app
- For systemd, update ExecStart to use timeout 1200.
