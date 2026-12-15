// Planning de chargement : un créneau par ligne, jour par jour (livraisons comptées dans les totaux du dépôt).
// « Clé » = n° de série de la date | rang du créneau dans la journée : elle alimente le planning du jour du tableau de bord.
let
    // Lecture du tableau « Livraisons » déjà chargé (la macro Tout actualiser l'actualise juste avant) : rien n'est recalculé.
    Feuille = Excel.CurrentWorkbook(){[Name = "Livraisons"]}[Content],
    Textes = {"Livraison", "Client", "Créneau", "Statut prépa", "Dans les totaux", "Affrétée"},
    Nombres = {"Pal SILO", "Pal SILO à faire", "Colis picking", "Colis picking à faire", "Hr SILO", "Hr SILO à faire",
               "Hr picking", "Hr picking à faire", "Palettes prévues", "Blocs prévus"},
    L0 = Table.TransformColumns(Table.SelectColumns(Feuille, Textes & Nombres & {"Date chargement", "Début créneau", "Fin créneau", "Échéance prépa"}),
        List.Transform(Textes, (c) => {c, fxText, type text}) & List.Transform(Nombres, (c) => {c, fxNum, type number})
        & {{"Date chargement", fxDate, type nullable date}, {"Début créneau", fxTime, type text}, {"Fin créneau", fxTime, type text},
           {"Échéance prépa", each if _ = null then null else DateTime.From(_), type nullable datetime}}),
    L = Table.Buffer(Table.SelectRows(L0, each [Livraison] <> "" and [#"Dans les totaux"] = "Oui" and [#"Date chargement"] <> null)),
    G = Table.Group(L, {"Date chargement", "Début créneau", "Fin créneau", "Créneau"}, {{"T", each _, type table}}),
    Heures = (t as text) as nullable number => if t = "" then null else
        try Number.From(Text.BeforeDelimiter(t, ":")) + Number.From(Text.AfterDelimiter(t, ":")) / 60 otherwise null,
    Somme = (t as table, c as text) as number => List.Sum({0} & List.RemoveNulls(Table.Column(t, c))),
    Lignes = List.Transform(Table.ToRecords(G), (g) =>
        let
            T = g[T],
            Pretes = Table.RowCount(Table.SelectRows(T, each List.Contains({"Terminée", "Expédiée"}, [#"Statut prépa"]))),
            Nb = Table.RowCount(T),
            hTot = Somme(T, "Hr SILO") + Somme(T, "Hr picking"),
            hReste = Somme(T, "Hr SILO à faire") + Somme(T, "Hr picking à faire")
        in
        [
            #"Date chargement" = g[#"Date chargement"], #"Début créneau" = g[#"Début créneau"], #"Créneau" = g[#"Créneau"],
            #"Début (h)" = Heures(g[#"Début créneau"]),
            #"Fin (h)" = let d = Heures(g[#"Début créneau"]), f = Heures(g[#"Fin créneau"]) in if f <> null and d <> null and f <= d then f + 24 else f,
            #"Échéance prépa" = List.Min(T[#"Échéance prépa"]),
            Livraisons = Nb, #"Prêtes" = Pretes, #"Non commencées" = Table.RowCount(Table.SelectRows(T, each [#"Statut prépa"] = "Non commencée")),
            #"Pal SILO" = Somme(T, "Pal SILO"), #"Pal SILO à faire" = Somme(T, "Pal SILO à faire"),
            #"Colis picking" = Somme(T, "Colis picking"), #"Colis picking à faire" = Somme(T, "Colis picking à faire"),
            #"Hr SILO à faire" = Somme(T, "Hr SILO à faire"), #"Hr picking à faire" = Somme(T, "Hr picking à faire"),
            Avancement = if hTot > 0 then 1 - hReste / hTot else (if Pretes = Nb then 1 else 0),
            #"Palettes prévues" = Somme(T, "Palettes prévues"), #"Blocs prévus" = Somme(T, "Blocs prévus"),
            #"Non affrétées" = Table.RowCount(Table.SelectRows(T, each [#"Affrétée"] = "Non")),
            Statut = if Pretes = Nb then "Tout est prêt" else if hReste = 0 then "Prêt (statuts à jour)" else "A préparer",
            Clients = Text.Combine(List.Distinct(List.Select(T[Client], each _ <> "")), " · "),
            #"N° livraisons" = Text.Combine(T[Livraison], ", ")
        ]),
    T0 = Table.FromRecords(Lignes, type table [
        #"Date chargement" = date, #"Début créneau" = text, #"Créneau" = text, #"Début (h)" = nullable number, #"Fin (h)" = nullable number,
        #"Échéance prépa" = nullable datetime,
        Livraisons = number, #"Prêtes" = number, #"Non commencées" = number, #"Pal SILO" = number, #"Pal SILO à faire" = number,
        #"Colis picking" = number, #"Colis picking à faire" = number, #"Hr SILO à faire" = number, #"Hr picking à faire" = number,
        Avancement = number, #"Palettes prévues" = number, #"Blocs prévus" = number, #"Non affrétées" = number, Statut = text,
        Clients = text, #"N° livraisons" = text]),
    Tri = Table.Sort(T0, {{"Date chargement", Order.Ascending}, {each if [#"Début créneau"] = "" then "99" else [#"Début créneau"], Order.Ascending}}),
    ParJour = Table.Group(Tri, {"Date chargement"}, {{"T", each Table.AddIndexColumn(_, "Rang", 1, 1, Int64.Type), type table}}),
    Rangs = if Table.IsEmpty(Tri) then Table.AddColumn(Tri, "Rang", each 0, Int64.Type) else Table.Combine(ParJour[T]),
    AvecCle = Table.AddColumn(Rangs, "Clé", each Text.From(Number.From([#"Date chargement"])) & "|" & Text.From([Rang]), type text),
    Ordre = Table.ReorderColumns(AvecCle, {"Clé", "Rang"} & List.RemoveItems(Table.ColumnNames(AvecCle), {"Clé", "Rang"}))
in
    Ordre
