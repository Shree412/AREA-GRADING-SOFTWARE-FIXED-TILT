v70 Auto Validate + Generate

Workflow:
- User clicks Generate Area Grading Excel.
- Validation runs automatically:
  * Missing pier numbers
  * Duplicate pier numbers
  * NGL = 0
  * PDF readable
- If validation fails, generation stops and shows the error.
- If validation passes, workbook generation starts immediately.
- No separate Check Input Files step.
