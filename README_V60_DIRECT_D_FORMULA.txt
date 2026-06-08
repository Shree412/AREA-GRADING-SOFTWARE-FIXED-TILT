v60 Real Patch
- Built from v59 but actual Python code is patched.
- Green detection is more permissive.
- Flat Land Report lists detected green piers.
- For each detected green pier, TOP OF PIER_Step-3 column D is replaced with:
  =VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)
- Example:
  D7662 = =VLOOKUP(A7662,'NGL-step-1'!$A:$G,4,FALSE)
- This directly makes Calculated FGL equal to Existing NGL/FGL.
