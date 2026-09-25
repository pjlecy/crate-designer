ws = wb.Worksheets("Designer Calculator")
cl = wb.Worksheets("Cut List")
for a in ("A6",):
    out.append(f"CutList {a}: {cl.Range(a).Formula2}")
for a in ("A6", "C6", "E6", "G6", "I6", "G13", "H13", "I13", "J13", "K13", "L13", "M13", "N13", "U13", "V13", "W13", "X13", "Y13", "AA13", "AB13", "AC13"):
    out.append(f"Des {a}: {ws.Range(a).Formula2}")
for a in ("B12", "C12", "D12", "E12", "F12", "G12", "H12", "I12", "J12", "K12", "L12", "M12", "N12"):
    out.append(f"Des {a}: {ws.Range(a).Text}")
for n in wb.Names:
    out.append(f"name {n.Name} = {n.RefersTo[:300]}")
