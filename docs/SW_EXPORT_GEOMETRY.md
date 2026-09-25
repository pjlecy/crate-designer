# SW Export geometry contract (Rev R)

## Coordinate frame

- Origin: outside corner of the base footprint at `(0, 0, 0)`
- **+X** = length (stringer direction), span `0 … L`
- **+Y** = width, span `0 … W`
- **+Z** = up
- Units: inches
- `L, W, H` = clear opening from Generate (`OD + 2×gap`; height `0` ⇒ pallet)

## Actual lumber section (profile map)

| ProfileKey | Thickness (Z or minor) | Face (major) |
|---|---|---|
| 1x4 | 0.75 | 3.5 |
| 2x3 | 1.5 | 2.5 |
| 2x4 | 1.5 | 3.5 |
| 2x6 | 1.5 | 5.5 |
| 4x4 | 3.5 | 3.5 |
| 4x6 | 3.5 | 5.5 |

Sketch lines are **member centerlines**. Length of each line must match BOM `Cut (in)`.

## Stack (Z)

### Pallet
1. Optional bottom deck · 2. Stringers · 3. Optional top deck on stringers

### Crate (AH-252-inspired)
1. Optional bottom deck  
2. **Stringers / skids** along +X  
3. **Bottom headers** on top of skids near ends (across +Y) — avoids Z-clash with stringers  
4. Optional **top deck** on header stack  
5. Base frame (2x4) · corner posts · top frame  
6. **Side / end diagonals** for racking — **only when walls are open** (`Wall` = `(none)`); omitted when ply/OSB sheathing is selected  
7. Cleats / lid braces  
8. Optional **PanelWall / PanelLid / PanelFloor** face members for Layout + export reference  

`postInset = 1.5` (2x4 thickness): rails and stiles **seat to post faces** (cut `L−3` / `W−3`).

## Style inference (Generate)

| Wall (N4) | Lid (N5) | Result |
|---|---|---|
| ply/OSB | ply/OSB | Sheathed / covered — panels, **no** lumber diagonals |
| ply/OSB | (none) | Sheathed sides — wall panels, **no** diagonals |
| (none) | any | Open crate — lumber diagonals for racking |

Empty Wall/Lid cells still default to plywood (legacy); set `(none)` explicitly for open construction.

## Member rules (match Generate BOM)

| Group | Profile | Length | Qty | Placement |
|---|---|---|---|---|
| Stringer | stringerProf | L | stringerQty | Along **+X**; Y spaced across W |
| Top / bottom deck | deck | **W** | qty | Along **+Y** across stringers; X spaced along L |
| Bottom header | stringerProf | W | 2 | Along +Y on skids at `X≈face/2` and `L−face/2` |
| Bottom / top rail | 2x4 | L−3 | 2 | Along +X between posts |
| Bottom / top stile | 2x4 | W−3 | 2 | Along +Y between posts |
| Corner post | 2x4 | H | 4 | Vertical at four corners |
| Side diagonal | 2x4 | √((L−3)²+H²) | 2 | Long faces — **open crates only** |
| End diagonal | 2x4 | √((W−3)²+H²) | 2 | End faces — **open crates only** |
| Side / end cleat | 1x4 | H / W | 4+4 | Nailers for sheathing |
| Lid brace | 2x3 | W | 2 | Across width above top frame |
| PanelWall | wallMat | face span | 4 | Left/right/front/back when sheathed |
| PanelLid / PanelFloor | lid/floor Mat | L×W | 0–1 | Horizontal skins when selected |

Pallet (`H=0`): stringers + optional decks only.

## SW Export sheet columns

`A` MemberID · `B` Group · `C` ProfileKey · `D` QtyInstance(=1) · `E–G` X1 Y1 Z1 · `H–J` X2 Y2 Z2 · `K` Length · `L` Description
