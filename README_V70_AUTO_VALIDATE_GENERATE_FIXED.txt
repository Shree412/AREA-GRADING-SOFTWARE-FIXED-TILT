v70 Fixed Auto Validate + Generate

One-button workflow:
- Button is always: Generate Area Grading Excel.
- On click, app validates:
  1. Missing/duplicate pier numbers
  2. NGL = 0
  3. PDF readability
- If validation fails, app shows:
  - Can't read PDF
  - Can't proceed. Pier number is missing.
  - Can't proceed. NGL value is wrong.
- If validation passes, Excel generation starts immediately in the background.
- No second Generate button and no Check Input Files workflow.
