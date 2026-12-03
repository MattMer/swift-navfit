# SV-1 Systems Interface Description

Swift NAVFIT is one system. Every interface is a file the user selects. There
are no network interfaces, services or background connections. A data file on a
mapped network drive is opened through Windows file sharing like any local file.

```mermaid
flowchart LR
  swift[("Swift NAVFIT<br/>(Access workspace)")]
  navfit[("NAVFIT98A .accdb")] <-- "I1 import / export / return" --> swift
  pdft["Official fillable PDF templates"] -- "I2 output" --> swift
  pdfi["Structured report PDFs"] -- "I3 import" --> swift
  ruad["RUAD roster CSV"] -- "I4 import" --> swift
  old[("Earlier Swift workspace")] -- "I5 data import (read-only DAO)" --> swift
  swift -- "I6 verified backup" --> bk[("Backup .accdb + verification.json")]
```

| ID | Interface | Direction | Format | Safeguards | Test runner |
| --- | --- | --- | --- | --- | --- |
| I1 | NAVFIT98A exchange | both | Access database (DAO) | Mapped field coverage; export baselines; returns reconciled before apply; source never modified | `test-navfit-exchange`, `test-external-import` |
| I2 | Official PDF output | out | PDF on NAVPERS fillable templates | Unique sanitized filenames without SSNs; overflow handling; readback of saved fields | `test-pdf-output`, `test-pdf-reading` |
| I3 | Structured PDF import | in | PDF (embedded form data) | Preview before commit; provenance retained | `test-external-import`, `test-pdf-reading`, `test-external-import` |
| I4 | RUAD roster import | in | CSV | Match preview; manual-change protection | `test-external-import -SamplePath <synthetic CSV>`, `test-external-import` |
| I5 | Earlier-workspace import | in | Access database, schema 35 (release 0.49.0) to current | Read-only DAO; source code never executed; every value verified before commit; blank target only | `test-workspace-migration`, `test-import-engine` |
| I6 | Backup and restore | out / in | Access database + JSON verification | Row-by-row verification; restore only into a blank workspace | `test-recovery` |
