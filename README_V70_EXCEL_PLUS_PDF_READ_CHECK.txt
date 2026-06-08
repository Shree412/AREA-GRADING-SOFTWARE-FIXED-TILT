v70 Update: Excel validation + simple PDF readability check

Pre-check now verifies:
1. Missing pier numbers.
2. Duplicate pier numbers.
3. NGL value equal to 0.
4. Whether the uploaded PDF can be opened/read.

It does NOT check PDF pier sequence.

Messages:
- Missing/duplicate pier issue:
  Can't proceed. Pier number is missing.
- NGL zero issue:
  Can't proceed. NGL value is wrong.
- PDF unreadable:
  Can't read PDF
- If checks pass:
  Okay to proceed for Grading Excel generation.
