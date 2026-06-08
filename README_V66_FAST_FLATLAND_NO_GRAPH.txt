v66 Fast Flat Land
- Flat-land processing is faster.
- PDF rendered at lower resolution.
- Checks exact mapped small circle only, not multiple nearby offsets.
- Skips graph refresh during flat-land processing.
- Still changes Step-3 D for detected green circles to:
  =VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)
- Flat Land progress/status retained.
