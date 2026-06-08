v73 Stable Safe Flat Land

Built from stable v70 base.

Purpose:
- Restore reliable website / normal Excel generation.
- Keep the Apply Flat Land button safe so it does not hang or crash.
- Flat Land applies to the workbook currently selected, so it works after Clamp too.

Flat Land behavior:
- Uses a conservative fast detector.
- If green piers are detected, Step-3 D is set to:
  =VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)
- If detection cannot classify the PDF reliably, it returns no changes instead of breaking the website.

Recommended workflow:
1. Generate Area Grading Excel.
2. Optional: Apply Clamp.
3. Optional: Apply Flat Land.
