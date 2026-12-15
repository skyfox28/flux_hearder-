// MLGT : emplacement de picking par article (colonnes MATNR / LGPLA).
// Paramètre « Fichier MLGT » vide = référentiel intégré (feuille Réf MLGT).
let
    Chemin = fxText(fxParam("Fichier MLGT (optionnel)")),
    DepuisFichier = () =>
        let
            Classeur = Excel.Workbook(File.Contents(Chemin), null, true),
            Feuille = Table.SelectRows(Classeur, each [Kind] = "Sheet"){0}[Data],
            T = fxPick(List.Buffer(Table.ToRows(Feuille)), 0, [art = {"MATNR", "Article"}, empl = {"LGPLA", "Emplacement"}])
        in
            T,
    DepuisTableau = Table.RenameColumns(Table.SelectColumns(Excel.CurrentWorkbook(){[Name = "tMLGT"]}[Content], {"Article", "Emplacement"}),
        {{"Article", "art"}, {"Emplacement", "empl"}}),
    Source = if Chemin = "" then DepuisTableau else DepuisFichier(),
    Cles = Table.AddColumn(Source, "ArtNorm", each fxArt([art]), type text),
    Uniques = Table.Distinct(Table.SelectRows(Cles, each [ArtNorm] <> ""), {"ArtNorm"}),
    Sortie = Table.TransformColumns(Table.SelectColumns(Uniques, {"ArtNorm", "empl"}), {{"empl", fxText, type text}})
in
    Table.RenameColumns(Sortie, {{"empl", "Emplacement"}})
