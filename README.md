# TextGrid → Excel `_Instance` Converter

A browser-based helper for the COALab Cog Phase 0 annotation pipeline. It converts
Praat PointTier events into rows for the Excel `_Instance` sheet, with `Segment_ID`
looked up automatically — so annotators don't have to copy events by hand.

## Use it

Open **https://peter-awe.github.io/textgrid-converter/**

1. Select your `.TextGrid` file. It must contain a PointTier named exactly
   `instances_A`, `instances_B`, or `instances_C`.
2. Select your master Excel file. It is used **only** to look up which `Segment_ID`
   each event falls into — it is never modified.
3. Click **Convert**, then copy the resulting rows into your `_Instance` sheet
   (at cell A2). Leave every other sheet untouched.

## How it works

Everything runs in the browser — no file is uploaded anywhere. The tool:

- parses the PointTier events from the TextGrid,
- looks up which `Segment_ID` each event falls into (from the Excel `Segments` sheet),
- outputs rows for the matching `_Instance` sheet (`SpeechLang_Instance` for
  `instances_A`, `Cognitive_Instance` for `instances_B`).

It outputs **only** `_Instance` rows. It never creates or modifies an Excel file.

## Files

| File | Purpose |
|---|---|
| `index.html` | The tool UI |
| `converter.js` | TextGrid parsing + Segment_ID mapping logic |
| `xlsx.full.min.js` | [SheetJS](https://sheetjs.com) — bundled locally; reads the uploaded `.xlsx` |
