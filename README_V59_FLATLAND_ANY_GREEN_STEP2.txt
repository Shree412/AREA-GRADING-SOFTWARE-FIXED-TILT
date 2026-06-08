v59 Flat Land Update
- Built from v58/v54 flow.
- First normal Excel generation remains unchanged.
- Flat Land is still applied only after generation through a button.
- Rule changed as requested: ANY pier detected with green PDF background is flattened.
- No consecutive-pier/minimum-run restriction is applied.
- Step-2 endpoint FGL values are forced to NGL for green start/end piers.
- Step-3 D values are forced to =H[row] for every detected green pier.
- This makes Difference in Elevation = 0 and cut/fill = 0 for green piers.
- Flat Land Report sheet lists detected green piers.
