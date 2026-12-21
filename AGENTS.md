# Repository instructions

## Project workflow

- `20_development/BKT-Legacy.pptm` is the PowerPoint add-in project. Its VBA modules and Ribbon XML are also tracked as `20_development/src/*` and `20_development/ribbonUI.xml`.
- After editing `20_development/ribbonUI.xml`, run `20_development/ribbonUI-import-from-xml` from the `20_development` directory to import it into the PPTM.
- VBA changes in `20_development/src/*` must be copied into the PPTM in PowerPoint or imported with `20_development/VBAImportExport/VBAImportExport.ppam`. That separate VBA import/export add-in does not work on macOS, so copy the code manually there.
- Use computer UI only when the user explicitly requires it.

See `20_development/DEV.md` for the full development and release workflow.
