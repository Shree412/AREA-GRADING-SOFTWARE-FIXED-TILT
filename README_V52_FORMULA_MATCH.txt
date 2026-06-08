v52 changes:
- Cutting/filling formulas in TOP OF PIER_Step-3 now exactly match the provided reference workbook:
  M row: =IF(J>0, $L$1*-$G*J, 0)
  N row: =IF(K<0, $L$1*-$G*K, 0)
- Preview totals use the same signed G-based logic as Excel.
- Input reader now filters trailing template/formula rows so extra unnecessary piers are not added at the end.
- 100000 pier capacity retained, but only real A/B/C/D pier rows are processed.
