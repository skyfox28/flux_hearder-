// Lit une valeur du tableau tParam (feuille Paramètres)
(cle as text) as any =>
let
    T = Excel.CurrentWorkbook(){[Name = "tParam"]}[Content],
    R = Table.SelectRows(T, each Text.Trim(Text.From(Record.Field(_, "Paramètre") ?? "")) = cle),
    V = if Table.IsEmpty(R) then null else R{0}[Valeur]
in
    V
