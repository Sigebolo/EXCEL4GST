# Structure Steering — EXCEL4GST

## Repo layout

```
EXCEL4GST/
├── .kiro/                          # Kiro agent config — REQUIRED, never ignored
│   ├── steering/                   # product / tech / structure (this file)
│   │   ├── product.md
│   │   ├── tech.md
│   │   └── structure.md
│   ├── specs/
│   │   └── excel-ai-gst-workpaper/ # spec-driven development for the fix
│   │       ├── requirements.md
│   │       ├── design.md
│   │       └── tasks.md
│   └── hooks/                      # agent hooks (guardrails)
│       └── guardrails.json
├── README.md                       # what it is, how to run it, how Kiro was used
├── LICENSE                         # open-source license (visible in About)
├── .gitignore                      # secrets + artefacts out; NEVER .kiro
└── (releases)                      # repaired workbook ships as a Release asset
```

## Conventions

- The original workbook (`GST_WORK_SHEET_20240331_MACRO_V12.xlsm`) is
  never committed here. It is attached to the tracking issue.
- A repaired workbook ships as a GitHub Release asset, not a git blob.
- Only Excel workpaper-related development goes in this repo.
- All docs are in English.
- Specs are written before code. If a change has no spec, write the spec
  first.
