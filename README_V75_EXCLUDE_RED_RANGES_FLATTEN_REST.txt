v75 Exclude Red / Non-Green Ranges

User now enters the smaller red/pink/cyan/non-green pier ranges to exclude.

Example:
45863-45880,45910,45925-45940

Software applies Flat Land to all other piers:
TOP OF PIER_Step-3 Column D =
=VLOOKUP(A[row],'NGL-step-1'!$A:$G,4,FALSE)

Works after normal generation and after clamp because it modifies the current workbook.
