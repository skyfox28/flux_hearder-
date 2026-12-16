// Détail par livraison : avancement VL06O + créneau de chargement (LIKP ou créneau fixe client) + affrètement (palettes, blocs prévus)
//  - une livraison affrétée absente de la VL06O est considérée comme expédiée
//  - les livraisons au code dépôt ou au client « départ direct » (Compans) sont listées à part et exclues des totaux
let
    Site = let s = fxText(fxParam("Site des départs directs")) in if s = "" then "Compans" else s,
    DureeCreneau = fxNum(fxParam("Durée d'un créneau LIKP (h)")),
    Marge = fxNum(fxParam("Préparation finie avant le créneau (min)")),
    CaleFin = Text.Lower(fxText(fxParam("Échéance calée sur (début / fin du créneau)"))) = "fin",
    HeureDefaut = let h = fxTime(fxParam("Heure de chargement estimée sans LIKP")) in if h = "" then "12:00" else h,
    Heures = (t as text) as number => Number.From(Text.Start(t, 2)) + Number.From(Text.Middle(t, 3, 2)) / 60,
    Etiq = (h as number) as text =>
        let hh = Number.RoundDown(Number.Mod(h, 24)), mn = Number.Round((h - Number.RoundDown(h)) * 60)
        in Text.From(hh) & "h" & (if mn > 0 then Text.PadStart(Text.From(mn), 2, "0") else ""),
    VersHeure = (h as number) as text =>
        let x = Number.Mod(h, 24), hh = Number.RoundDown(x), mn = Number.Round((x - hh) * 60)
        in Text.PadStart(Text.From(hh), 2, "0") & ":" & Text.PadStart(Text.From(mn), 2, "0"),
    Regles = List.Transform(Table.ToRecords(Excel.CurrentWorkbook(){[Name = "tCreneauxClients"]}[Content]), (r) =>
        [cle = fxText(Record.Field(r, "Client (mot-clé)")), debut = fxTime(r[#"Début"]), fin = fxTime(r[Fin]),
         fin1 = Text.Lower(fxText(Record.Field(r, "Prêt pour (début / fin)"))) = "fin"]),
    MotsInterco = fxListe("tInterco"),
    ReglesOk = List.Select(Regles, each [cle] <> "" and [debut] <> "" and [fin] <> ""),

    // --- VL06O agrégée par livraison
    // Lecture du tableau « Preparation » déjà chargé dans la feuille (la macro Tout actualiser l'actualise juste avant) :
    // la VL06O n'est pas relue une deuxième fois.
    Feuille = Excel.CurrentWorkbook(){[Name = "Preparation"]}[Content],
    Textes = {"Livraison", "Réceptionnaire", "Ville", "Circuit", "Interco", "Plateforme interco", "Statut prélèvement",
              "Statut WM", "Avancement", "Avancement SILO", "Sans fiche article"},
    Nombres = {"Priorité", "Colis", "Pal SILO", "Colis picking", "Hr SILO", "Hr picking"},
    Prep0 = Table.TransformColumns(Table.SelectColumns(Feuille, Textes & Nombres & {"Date chargement"}),
        List.Transform(Textes, (c) => {c, fxText, type text}) & List.Transform(Nombres, (c) => {c, fxNum, type number})
        & {{"Date chargement", fxDate, type nullable date}}),
    Prep = Table.Buffer(Table.SelectRows(Prep0, each [Livraison] <> "")),
    Groupes = Table.Group(Prep, {"Livraison"}, {{"P", each _, type table}}),
    VL = Table.FromRecords(List.Transform(Table.ToRecords(Groupes), (g) =>
        let
            P = g[P], p0 = P{0},
            Fait = Table.SelectRows(P, each [Avancement] = "Fait"),
            FaitS = Table.SelectRows(P, each [#"Avancement SILO"] = "Fait"),
            S = List.Distinct(List.Transform(P[#"Statut prélèvement"], each if _ = "" then "A" else _)),
            W = List.Distinct(List.Transform(P[#"Statut WM"], each if _ = "" then "A" else _)),
            Somme = (t as table, c as text) as number => List.Sum({0} & List.RemoveNulls(Table.Column(t, c)))
        in
        [
            LivNorm = let t = Text.TrimStart(g[Livraison], "0") in if t = "" then g[Livraison] else t,
            Livraison = g[Livraison],
            dc = p0[#"Date chargement"], nom = p0[#"Réceptionnaire"], ville = p0[Ville], circuit = p0[Circuit], prio = p0[#"Priorité"],
            interco = p0[Interco], plateforme = p0[#"Plateforme interco"],
            statut = if Table.RowCount(Fait) = Table.RowCount(P) and Table.RowCount(FaitS) = Table.RowCount(P) then "Terminée" else if Table.IsEmpty(Fait) and List.AllTrue(List.Transform(S, each _ = "A")) then "Non commencée" else "En cours",
            ot = if W = {"C"} then "OT créés" else if List.AllTrue(List.Transform(W, each _ = "A")) then "OT non créés" else "OT partiels",
            postes = Table.RowCount(P), colis = Somme(P, "Colis"),
            palSilo = Somme(P, "Pal SILO"), palSiloF = Somme(FaitS, "Pal SILO"),
            colisPick = Somme(P, "Colis picking"), colisPickF = Somme(Fait, "Colis picking"),
            hrSilo = Somme(P, "Hr SILO"), hrSiloF = Somme(FaitS, "Hr SILO"),
            hrPick = Somme(P, "Hr picking"), hrPickF = Somme(Fait, "Hr picking"),
            sansFiche = Table.RowCount(Table.SelectRows(P, each [#"Sans fiche article"] = "Oui"))
        ]), type table [
            LivNorm = text, Livraison = text, dc = nullable date, nom = text, ville = text, circuit = text, prio = number,
            interco = text, plateforme = text, statut = text, ot = text, postes = number, colis = number,
            palSilo = number, palSiloF = number, colisPick = number, colisPickF = number,
            hrSilo = number, hrSiloF = number, hrPick = number, hrPickF = number, sansFiche = number
        ]),
    AvecVL = not Table.IsEmpty(VL),
    AF = Table.Buffer(Affretement),
    VLb = Table.Buffer(VL),
    // dictionnaires n° de livraison -> ligne (recherche directe, sans jointure ligne à ligne)
    Dico = (t0 as table) as record => let t = Table.Distinct(t0, {"LivNorm"}) in Record.FromList(Table.ToRecords(t), Table.Column(t, "LivNorm")),
    DVL = Dico(VLb), DAF = Dico(AF), DK = Dico(Table.Buffer(LIKP)),
    Cles = List.Distinct(List.Combine({Table.Column(VLb, "LivNorm"), Table.Column(AF, "LivNorm")})),
    Lignes = List.Transform(Cles, (cle) =>
        let
            v = Record.FieldOrDefault(DVL, cle, null),
            a = Record.FieldOrDefault(DAF, cle, null),
            k = Record.FieldOrDefault(DK, cle, null),
            ext = a <> null and a[#"Départ direct"],
            nom = if v <> null then v[nom] else a[Client],
            jour = if k <> null then k[#"Date LIKP"] else if v <> null and v[dc] <> null then v[dc] else if a <> null then a[#"Date enlèvement"] else null,
            regle = List.First(List.Select(ReglesOk, (x) => Text.Contains(fxCompact(nom), fxCompact(x[cle]))), null),
            heureK = if k <> null then k[#"Heure LIKP"] else "",
            deb = if regle <> null then Heures(regle[debut]) else if heureK <> "" then Heures(heureK) else null,
            fin = if regle <> null then Heures(regle[fin]) else if deb <> null then deb + DureeCreneau else null,
            refFin = if regle <> null then regle[fin1] else CaleFin,
            srcC = if regle <> null then "Créneau fixe " & regle[cle] else if heureK <> "" then "LIKP" else if k <> null then "LIKP sans heure" else "Sans créneau",
            hEch = if deb = null then Heures(HeureDefaut) else (if refFin then fin else deb) - Marge / 60,
            ech = if jour = null then null else DateTime.From(jour) + #duration(0, 0, Number.Round(hEch * 60), 0),
            statut = if ext then "Départ " & Site else if v <> null then v[statut] else if AvecVL then "Expédiée" else "Hors VL06O",
            source = if ext then "Départ direct " & Site else if v <> null and a <> null then "VL06O + affrètement"
                     else if v <> null then "VL06O · non affrété" else if AvecVL then "Affrètement · expédiée" else "Affrètement · hors VL06O",
            z = (f as text) as number => if v = null then 0 else Record.Field(v, f),
            hTot = z("hrSilo") + z("hrPick"),
            hReste = (z("hrSilo") - z("hrSiloF")) + (z("hrPick") - z("hrPickF")),
            motA = if a <> null then fxMotCle(a[Client], MotsInterco) else null
        in
        [
            #"Date chargement" = jour,
            #"Créneau" = if deb = null then "Sans créneau" else Etiq(deb) & "–" & Etiq(fin),
            #"Début créneau" = if deb = null then "" else VersHeure(deb),
            #"Fin créneau" = if fin = null then "" else VersHeure(fin),
            #"Source créneau" = srcC,
            #"Échéance prépa" = ech,
            #"Échéance estimée" = if deb = null and jour <> null then "Oui" else "",
            Livraison = if v <> null then v[Livraison] else a[Livraison],
            Client = nom ?? "",
            Ville = if v <> null then v[ville] else a[Ville],
            Circuit = if v <> null then v[circuit] else "",
            #"Priorité" = if v <> null then v[prio] else null,
            #"Statut prépa" = statut,
            #"Statut OT" = if v <> null then v[ot] else "",
            Source = source,
            #"Dans les totaux" = if ext then "Non" else "Oui",
            #"Nb postes" = z("postes"),
            Colis = z("colis"),
            #"Pal SILO" = z("palSilo"),
            #"Pal SILO à faire" = z("palSilo") - z("palSiloF"),
            #"Colis picking" = z("colisPick"),
            #"Colis picking à faire" = z("colisPick") - z("colisPickF"),
            #"Hr SILO" = z("hrSilo"),
            #"Hr SILO à faire" = z("hrSilo") - z("hrSiloF"),
            #"Hr picking" = z("hrPick"),
            #"Hr picking à faire" = z("hrPick") - z("hrPickF"),
            Avancement = if v = null then (if AvecVL and a <> null then 1 else null) else if hTot > 0 then 1 - hReste / hTot else (if v[statut] = "Terminée" then 1 else 0),
            #"Affrétée" = if a <> null then "Oui" else "Non",
            Transporteur = if a <> null then a[Transporteur] else "Non affrété",
            #"Palettes prévues" = if a <> null then a[Palettes] else null,
            #"Blocs prévus" = if a <> null then a[Blocs] else null,
            #"Pal entières" = if a <> null then a[#"Pal entières"] else null,
            #"Cartons PK" = if a <> null then a[#"Cartons PK"] else null,
            #"Poids brut (kg)" = if a <> null then a[#"Poids brut"] else null,
            #"Date enlèvement" = if a <> null then a[#"Date enlèvement"] else null,
            Adresse = if a <> null then a[Adresse] else "",
            CP = if a <> null then a[CP] else "",
            #"Code dépôt" = if a <> null then a[#"Code dépôt"] else "",
            Commentaires = if a <> null then a[Commentaires] else "",
            #"Date chargement VL06O" = if v <> null then v[dc] else null,
            #"Date LIKP" = if k <> null then k[#"Date LIKP"] else null,
            #"Heure LIKP" = heureK,
            Interco = if v <> null then v[interco] else if motA <> null then "Oui" else "",
            #"Plateforme interco" = if v <> null then v[plateforme] else motA ?? "",
            #"Postes sans fiche article" = z("sansFiche")
        ]),
    Type = type table [
        #"Date chargement" = nullable date, #"Créneau" = text, #"Début créneau" = text, #"Fin créneau" = text, #"Source créneau" = text,
        #"Échéance prépa" = nullable datetime, #"Échéance estimée" = text, Livraison = text, Client = text, Ville = text,
        Circuit = text, #"Priorité" = nullable number, #"Statut prépa" = text, #"Statut OT" = text, Source = text,
        #"Dans les totaux" = text, #"Nb postes" = number, Colis = number, #"Pal SILO" = number, #"Pal SILO à faire" = number,
        #"Colis picking" = number, #"Colis picking à faire" = number, #"Hr SILO" = number, #"Hr SILO à faire" = number,
        #"Hr picking" = number, #"Hr picking à faire" = number, Avancement = nullable number, #"Affrétée" = text,
        Transporteur = text, #"Palettes prévues" = nullable number, #"Blocs prévus" = nullable number,
        #"Pal entières" = nullable number, #"Cartons PK" = nullable number, #"Poids brut (kg)" = nullable number,
        #"Date enlèvement" = nullable date, Adresse = text, CP = text, #"Code dépôt" = text, Commentaires = text,
        #"Date chargement VL06O" = nullable date, #"Date LIKP" = nullable date, #"Heure LIKP" = text, Interco = text,
        #"Plateforme interco" = text, #"Postes sans fiche article" = number
    ],
    T = Table.FromRecords(Lignes, Type),
    Tri = Table.Sort(T, {{"Date chargement", Order.Ascending}, {each if [#"Début créneau"] = "" then "99" else [#"Début créneau"], Order.Ascending}, {"Livraison", Order.Ascending}})
in
    Tri
