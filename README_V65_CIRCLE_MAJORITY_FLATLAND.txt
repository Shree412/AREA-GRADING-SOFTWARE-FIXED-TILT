v65 Circle-Majority Flat Land
- Checks majority colour inside the small pier circle/marker.
- Ignores dark cross marks, black grid/text, and dark-blue labels.
- Majority green circle -> Step-3 D is set to:
  =VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)
- Majority red/pink/cyan/non-green circle -> no change.
- Flat Land still runs with progress/status.
