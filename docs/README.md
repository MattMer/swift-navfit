# Swift NAVFIT user documentation

- [User guide (PDF)](Swift_NAVFIT_User_Guide.pdf): version 3.5, for Swift NAVFIT 0.62.0-dev, schema 52.
- [User guide source](Swift_NAVFIT_User_Guide.md): the Markdown the PDF is built from.
- [Architecture description](architecture/Swift_NAVFIT_Architecture_Description.md): DoDAF 2.02 fit-for-purpose views in the ISO/IEC/IEEE 42010 structure.
- [Screen-reader test](Accessibility_Screen_Reader_Test.md): the attended NVDA/JAWS procedure.
- [PERS-32 reject coverage](PERS32_Reject_Coverage.md): each reason PERS-32 rejects a report, and the check that catches it.

## Regenerate the PDF

With the Python packages `reportlab` and `pypdf` installed, run from the repository:

```powershell
python scripts/build_user_guide.py
```

The renderer uses Segoe UI on Windows, otherwise Helvetica, and reads the version line from the guide. It runs twice: the first pass finds where chapters start, the second fills those page numbers into the contents. After changes, look at every page and check the contents links and bookmarks before publishing.
