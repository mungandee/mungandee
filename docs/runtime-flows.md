# Runtime Flows

## Overview

The runtime entry point is `แทนคำไทย.py`.

Primary sheet responsibilities:

- `Sheet1`: Chinese -> Thai replacement using `vocab.json` via `VocabEngine`
- `Sheet2`: Thai -> Thai normalization using `แทนคำ.json`; vocab block extraction to `E:H`
- `Sheet3`: Read source from `A`, write replaced/validated result to `C`
- `Sheet4`: Sync `chinese/thai` records into `vocab.json` on save

## Event Routing

- `OnSheetChange`
  - `Sheet1` -> monitor flow
  - `Sheet2` -> Thai flow + immediate trigger to `Sheet3` pipeline
  - `Sheet3` -> source pipeline
  - `Sheet4` -> reserved hook
- `OnSheetCalculate`
  - `Sheet3` only, supports formula-driven updates
- `OnAfterSave`
  - `Sheet4` sync into `vocab.json`

## Data Stores

- `data/แทนคำ.json`: Thai -> Thai replacement dictionary (Sheet2 flow)
- `data/vocab.json`: Chinese -> Thai vocabulary (Sheet1/Sheet3/Sheet4 flows)
- `data/vocab_audit.log`: write audit trail for sync actions

## Key Guarantees

- Sheet1 never falls back to `แทนคำ.json` replacement.
- Sheet2 extraction starts at `E2:H2`.
- Sheet3 keeps `A` untouched and writes output/status to `C`.
- Sheet4 status messages include canonical/traditional context for duplicate/conflict.
