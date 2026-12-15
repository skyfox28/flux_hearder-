// Valeurs non vides de la première colonne d'un tableau de la feuille Listes
(nomTableau as text) as list =>
let
    T = Excel.CurrentWorkbook(){[Name = nomTableau]}[Content],
    V = List.Transform(Table.Column(T, Table.ColumnNames(T){0}), fxText)
in
    List.Select(V, each _ <> "")
