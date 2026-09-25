# Rev Q Full QA Report

## Verdict
**Pass** — dropdowns, Generate (pallet/crate), panel geometry, nest remnant math, purchase totals, and lumber OK/validation checked out. No critical math bugs found.

## What was tested
- Generate dropdowns (stringer, decks, floor, wall, lid)
- Height=0 pallet mode (no walls/lid; Wall/Lid locked)
- Crate panels + clear-opening with gap 0 and gap 1"
- `(none)` skips wall/lid panels
- Nest map remnant vs piece area vs sheet allocation
- Cut List X/Y + cutting diagram shapes
- Lumber BOM validation + stringer qty/length/boards
- Purchase Summary buy list (no `#SPILL!`) + combined cost

## Math spot-checks (48×40×36, gap 0, OSB 7/16 walls+lid)
| Check | Result |
|---|---|
| Clear opening | `48.00 x 40.00 x 36.00` |
| Side / front / lid cuts | 48×36 / 40×36 / 48×40 |
| Nest sheets | 3 |
| Used area | 8,256 in² |
| Allocated | 3 × 48×96 = 13,824 in² |
| Remnant sum | 1,248+1,440+2,880 = **5,568** (= alloc − used) |
| Purchase sheets to buy | **3** (matches nest) |
| Combined $ | lumber + sheets (matches) |
| Gap +1" clear | `50.00 x 42.00 x 38.00`; side wall 50×38 |

## Functionality
| Area | Status |
|---|---|
| Dropdowns K4/K5/K6/K7/N4/N5 | OK |
| Pallet Height=0 | OK |
| Crate Generate → 5 panels | OK |
| Nest diagram shapes | OK (11) |
| Cut List X/Y | OK |
| Purchase FILTER spill | OK (fixed earlier) |
| Wall/Lid `(none)` | OK |

## Notes (non-blocking)
- Nest map and cutting-diagram title both use column **AJ** (map at rows 11–15, title at AJ21). Looks stacked on purpose; not a math error.
- Lumber **Efficiency** / **Waste** in the top summary are lumber metrics, not panel nest %. Panel waste shows on the panel table (e.g. ~40% for the 3-sheet OSB nest).
- After the earlier file repair, Rev Q VBA is on restored sheets; Generate card was rebuilt to match. If anything still looks like old Rev P labels, reopen this saved Rev Q file.

## Not exhaustively proven
- Every mixed-profile lumber pool for all stock catalogs
- Kerf edge cases at exact fit boundaries
- Multi-material panel nests (only OSB 7/16 exercised end-to-end)
