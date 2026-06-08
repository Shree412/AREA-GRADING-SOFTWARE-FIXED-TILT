v53 Fixes:
- Removes leftover/template pier rows after actual input count in NGL, Step-3, Step-2 and Final sheets.
- Restores reference cut/fill formulas exactly: M=IF(J>0,$L$1*-$G*J,0), N=IF(K<0,$L$1*-$G*K,0).
- M1/N1 use SUM over actual generated rows only.
- Preview totals use the same signed G logic as Excel.
