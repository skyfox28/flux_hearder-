// LIKP : date et heure de chargement par livraison.
// Sources cumulées : le tableau « tLIKP » (feuille Collage LIKP, prioritaire), puis toutes les extractions
// du dossier « Dossier ou fichier LIKP », de la plus récente à la plus ancienne.
// Colonnes reconnues : VBELN / Livraison, LDDAT / Date de chargement, LDUHR / Heure de chargement (à défaut KODAT / KOUHR).
let
    Spec = [
        liv = {"VBELN", "Livraison", "Delivery"},
        ld = {"LDDAT", "Date de chargement", "Date chargement", "Loading date"},
        lt = {"LDUHR", "Heure de chargement", "Heure chargement", "Loading time"},
        kd = {"KODAT", "Date de prélèvement", "Date prélèvement"},
        kt = {"KOUHR", "Heure de prélèvement", "Heure prélèvement"},
        route = {"ROUTE", "Itinéraire"}
    ],
    Chiffres = (x as text) as logical => x <> "" and Text.Select(x, {"0".."9"}) = x,
    DateLikp = (v as any) as nullable date =>
        let x = fxText(v)
        in if Text.Length(x) = 8 and Chiffres(x) then
                try #date(Number.From(Text.Start(x, 4)), Number.From(Text.Middle(x, 4, 2)), Number.From(Text.End(x, 2))) otherwise null
           else fxDate(v),
    HeureLikp = (v as any) as text =>
        let x = fxText(v)
        in if Value.Is(v, type number) and v >= 1 and v < 240000 and Number.RoundDown(v) = v then
                (let p = Text.PadStart(Text.From(v), 6, "0") in Text.Start(p, 2) & ":" & Text.Middle(p, 2, 2))
           else if Text.Length(x) = 6 and Chiffres(x) then Text.Start(x, 2) & ":" & Text.Middle(x, 2, 2)
           else fxTime(v),
    Tableau =
        let
            TL = Excel.CurrentWorkbook(){[Name = "tLIKP"]}[Content]
        in
            fxPick({Table.ColumnNames(TL)} & List.Buffer(Table.ToRows(TL)), 0, Spec),
    Chemin = fxChemin(fxParam("Dossier ou fichier LIKP")),
    LireFichier = (contenu as binary) as table =>
        let
            Classeur = Excel.Workbook(contenu, null, true),
            Feuille = Table.SelectRows(Classeur, each [Kind] = "Sheet"){0}[Data],
            LignesF = List.Buffer(Table.ToRows(Feuille)),
            H = List.First(List.Select(List.Positions(List.FirstN(LignesF, 10)), (i) =>
                List.ContainsAny(List.Transform(LignesF{i}, fxNorm), {"vbeln", "livraison", "delivery"})), null)
        in
            if H = null then #table(Record.FieldNames(Spec), {}) else fxPick(LignesF, H, Spec),
    // extractions des N derniers jours (paramètre ; au moins la plus récente), la plus récente d'abord
    Jours = fxNum(fxParam("LIKP : extractions lues (jours)")),
    TousF = if Chemin = "" then #table({"Content", "Date modified"}, {}) else fxFichiers(Chemin),
    Recents = if Jours <= 0 or Table.RowCount(TousF) <= 1 then TousF
              else let R = Table.SelectRows(TousF, each [#"Date modified"] = null or [#"Date modified"] >= DateTime.LocalNow() - #duration(Jours, 0, 0, 0))
                   in if Table.IsEmpty(R) then Table.FirstN(TousF, 1) else R,
    // toutes ces extractions, la plus récente d'abord (elle l'emporte en cas de doublon) ;
    // un fichier illisible est ignoré
    Fichier =
        if Chemin = "" then #table(Record.FieldNames(Spec), {})
        else Table.Combine({#table(Record.FieldNames(Spec), {})} & List.Transform(Recents[Content], (c) =>
            try LireFichier(c) otherwise #table(Record.FieldNames(Spec), {}))),
    Tout = Table.Combine({Tableau, Fichier}),
    Lignes = List.Transform(Table.ToRecords(Tout), (r) =>
        let
            n = Text.TrimStart(Text.Select(fxText(r[liv]), {"0".."9"}), "0"),
            d1 = DateLikp(r[ld]),
            d = if d1 <> null then d1 else DateLikp(r[kd]),
            t0 = if d1 <> null then HeureLikp(r[lt]) else HeureLikp(r[kt]),
            t = if t0 = "00:00" then "" else t0
        in
            [LivNorm = n, #"Date LIKP" = d, #"Heure LIKP" = t, Route = fxText(r[route])]),
    T = Table.FromRecords(Lignes, type table [LivNorm = text, #"Date LIKP" = nullable date, #"Heure LIKP" = text, Route = text]),
    Valides = Table.SelectRows(T, each Text.Length([LivNorm]) >= 6 and [#"Date LIKP"] <> null),
    Uniques = Table.Distinct(Valides, {"LivNorm"})
in
    Uniques
