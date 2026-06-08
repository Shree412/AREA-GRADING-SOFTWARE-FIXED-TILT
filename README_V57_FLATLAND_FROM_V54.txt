v57:
- Built from stable v54 base.
- Original input page and first Excel generation are unchanged.
- Original cut/fill logic from v54 is preserved.
- Flat Land is added only as a post-generation button, like Clamp.
- Uses PyMuPDF for PDF reading, fixing the UTF-8 codec error.
- Long green runs >= 5 piers are flattened in Step-3 by setting Calculated FGL = Existing NGL/FGL.
- Small green patches <= 4 piers are ignored.
