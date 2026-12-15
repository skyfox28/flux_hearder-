// Fichier Article : UQ/PAL par article (UQA = PAL, hors ROH et ZNVM).
// Paramètre « Fichier Article » vide = référentiel intégré (feuille Réf Articles).
let
    Chemin = fxText(fxParam("Fichier Article (optionnel)")),
    DepuisFichier = () =>
        let
            Classeur = Excel.Workbook(File.Contents(Chemin), null, true),
            Feuilles = Table.SelectRows(Classeur, each [Kind] = "Sheet"),
            Bonne = List.First(List.Select(Table.ToRecords(Feuilles), (f) =>
                let r = Table.ToRows(f[Data]), H = if List.IsEmpty(r) then {} else List.Transform(r{0}, fxNorm)
                in List.Contains(H, "article") and List.Contains(H, "uqa")), null),
            Lignes = if Bonne = null then error "Fichier Article : colonnes « Article » et « UQA » introuvables." else List.Buffer(Table.ToRows(Bonne[Data])),
            T = fxPick(Lignes, 0, [art = {"Article"}, tyar = {"TyAr"}, uqa = {"UQA"}, n = {"Numér.", "UQ/PAL"}, g4 = {"Groupe d'articles 4"}, g5 = {"Groupe d'articles 5"}]),
            Filtre = Table.SelectRows(T, each fxText([uqa]) = "PAL" and not List.Contains({"ROH", "ZNVM"}, fxText([tyar])))
        in
            Filtre,
    DepuisTableau =
        let
            T = Excel.CurrentWorkbook(){[Name = "tArticles"]}[Content]
        in
            Table.RenameColumns(Table.SelectColumns(T, {"Article", "TyAr", "UQA", "UQ/PAL", "Marque", "Format"}),
                {{"Article", "art"}, {"TyAr", "tyar"}, {"UQA", "uqa"}, {"UQ/PAL", "n"}, {"Marque", "g4"}, {"Format", "g5"}}),
    Source = if Chemin = "" then DepuisTableau else DepuisFichier(),
    Cles = Table.AddColumn(Source, "ArtNorm", each fxArt([art]), type text),
    NonVides = Table.SelectRows(Cles, each [ArtNorm] <> ""),
    Uniques = Table.Distinct(NonVides, {"ArtNorm"}),
    Sortie = Table.FromRecords(List.Transform(Table.ToRecords(Uniques), (r) => [
        ArtNorm = r[ArtNorm],
        #"UQ/PAL" = let v = fxNum(r[n]) in if v > 0 then v else null,
        TyAr = fxText(r[tyar]),
        Marque = fxText(r[g4]),
        Format = let f = fxText(r[g5]) in if f = "" then "Standard" else f
    ]), type table [ArtNorm = text, #"UQ/PAL" = nullable number, TyAr = text, Marque = text, Format = text])
in
    Sortie
