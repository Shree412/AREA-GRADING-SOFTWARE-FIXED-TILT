v70 Excel-Only Validation

PDF validation has been removed.

Pre-check now verifies only:
1. Missing pier numbers.
2. Duplicate pier numbers.
3. NGL value equal to 0.

Messages:
- Missing/duplicate pier issue:
  Can't proceed. Pier number is missing.
- NGL zero issue:
  Can't proceed. NGL value is wrong.
- If checks pass:
  Okay to proceed for Grading Excel generation.

PDF is still uploaded and used later for normal workbook generation/flat-land processing, but it is not validated during pre-check.
