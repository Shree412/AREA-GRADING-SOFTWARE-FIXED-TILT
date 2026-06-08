v70 Pre-Generation Input Validation

Workflow:
1. Upload NGL Excel/CSV and contour PDF.
2. Click 'Check Input Files'.
3. If pier number is missing or duplicated:
   - Displays: Can't proceed. Pier number is missing.
4. If any NGL value is 0:
   - Displays: Can't proceed. NGL value is wrong.
5. If both pier number and NGL are okay:
   - Displays: Okay to proceed for Grading Excel generation.
6. Only then the 'Generate Grading Excel' button appears.

Also includes best-effort PDF serial pier-number check when PDF text is extractable.
Flat-land and other v69 features are retained.
