v69 Fast Circle + Input Validation

Flat Land:
- Uses hybrid fast detection:
  1. Cheap green-mask candidate scan.
  2. Small circle-majority verification only for candidate green piers.
- This is faster than scanning every pier circle fully.
- For verified green circles, Step-3 D is set to:
  =VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)

Input Validation before generation:
- Checks Excel/CSV pier numbers are serial and not missing.
- Checks no NGL value is zero.
- Performs best-effort PDF pier serial left-to-right validation when PDF text is extractable.
- If PDF text cannot be reliably extracted, it warns/skips PDF serial validation instead of blocking generation.
