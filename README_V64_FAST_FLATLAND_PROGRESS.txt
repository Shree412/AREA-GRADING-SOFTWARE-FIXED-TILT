v64 Fast Flat Land + Progress
- Apply Flat Land now runs as a background job with percentage/status page.
- Coordinate-based PDF colour sampling is faster.
- For green-detected piers, TOP OF PIER_Step-3 Column D is replaced with:
  =VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)
- No detection report sheet is created.
- Use Gunicorn with one worker:
  gunicorn --workers 1 --threads 2 --timeout 1200 -b 0.0.0.0:5000 app:app
