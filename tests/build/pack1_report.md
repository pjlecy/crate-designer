# Pack 1 verification

| Check | RevR (before) | RevS (after) |
|---|---|---|
| E6 | 13.0 | 13.0 |
| CutList F3 | 13.0 | 13.0 |
| Purchase C5 | 13.0 | 13.0 |
| Cut List BOARD rows | 16 | 13 |
| Cut List stock | 1x4 2@96, 1x4 2@120, 2x3 1@96, 2x4 5@96, 2x4 1@144, 2x6 3@144, 4x4 2@144 | 1x4 3@120, 2x3 1@96, 2x4 4@144, 2x6 3@144, 4x4 2@144 |
| Purchase stock | 1x4 3@120, 2x3 1@96, 2x4 4@144, 2x6 3@144, 4x4 2@144 | 1x4 3@120, 2x3 1@96, 2x4 4@144, 2x6 3@144, 4x4 2@144 |
| stock match | False | True |
| K13 | 176.7% | 22.1% |
| J13 | 63.625 | 63.625 |
| AB13 | 288.0 | 288.0 |
| D3 validation | type=2 op=6 f1=0 f2= | type=2 op=1 f1=0 f2=0.5 |
| T6 sheets | 3.0 | 3.0 |
| nest | {'sheets': 3, 'pieces': 5, 'overhang': 0.0, 'kerf_violations': 0} | {'sheets': 3, 'pieces': 5, 'overhang': 0.0, 'kerf_violations': 0} |
| errors | [] | [] |
| kerf edge: shelf 24x30+24x20 on 48x96 | {'T6': 1.0, 'sheets': 1, 'pieces': 4, 'overhang': 0.125, 'kerf_violations': 0} | {'T6': 1.0, 'sheets': 1, 'pieces': 4, 'overhang': 0.0, 'kerf_violations': 0} |
| kerf edge: grid 24x24 x4 on 48x96 | {'T6': 2.0, 'sheets': 1, 'pieces': 4, 'overhang': 0.125, 'kerf_violations': 0} | {'T6': 2.0, 'sheets': 2, 'pieces': 4, 'overhang': 0.0, 'kerf_violations': 0} |
| kerf edge: mixed 47.9x20 + 23.9x10 | {'T6': 2.0, 'sheets': 2, 'pieces': 6, 'overhang': 0.0, 'kerf_violations': 0} | {'T6': 2.0, 'sheets': 2, 'pieces': 6, 'overhang': 0.0, 'kerf_violations': 0} |
