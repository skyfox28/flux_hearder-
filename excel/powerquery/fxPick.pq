// Construit une table à partir des lignes brutes d'une feuille :
// rows = Table.ToRows(feuille), h = index de la ligne d'en-têtes, spec = [clé = {noms possibles}]
(rows as list, h as number, spec as record) as table =>
let
    Cles = Record.FieldNames(spec),
    Entetes = rows{h},
    Idx = List.Transform(Cles, (k) => fxCol(Entetes, Record.Field(spec, k))),
    Donnees = List.Skip(rows, h + 1),
    Lignes = List.Transform(Donnees, (r) => List.Transform(Idx, (i) => if i = null then null else r{i}))
in
    Table.FromRows(Lignes, Cles)
