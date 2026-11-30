# Tools for maintaining the course


- `excel/common.py`: shared styles (colour code, fonts, chart tidying, self-check cells).
- `excel/lessons_a.py`, `lessons_b.py`, `lessons_c.py`: build workbooks 1–4, 5–8 and 9–12 into `workbooks/`.
- `excel/verify.py`: recalculates every workbook, checks for formula errors, and fills each yellow Practice cell with the right answer to confirm every check says Correct (needs LibreOffice).

```
cd tools/excel
python lessons_a.py && python lessons_b.py && python lessons_c.py
python verify.py
```
