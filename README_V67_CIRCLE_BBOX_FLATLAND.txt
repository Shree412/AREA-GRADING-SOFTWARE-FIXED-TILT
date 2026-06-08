v67 Circle BBox Flat Land
- Fixes colour identification by mapping piers to the actual blue marker/table field, not the full contour background.
- Checks the majority colour inside the small pier circle/marker only.
- Ignores dark cross marks, grid/text, and dark-blue labels.
- Majority green circle -> Step-3 D is set to:
  =VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)
- Majority red/pink/cyan/non-green circle -> no change.
- Flat Land progress/status retained; graph refresh skipped from v66 for speed.
