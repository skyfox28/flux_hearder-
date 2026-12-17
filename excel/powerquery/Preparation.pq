// VL06O (dernière extraction du dossier) : un poste par ligne, avec le calcul de préparation du classeur Analyse_Activité_Préparation
//  - postes à Number of Packages = 0 exclus
//  - Pal SILO = arrondi inférieur (colis ÷ UQ/PAL), Colis SILO = Pal SILO × UQ/PAL, Colis picking = reste
//  - Hr SILO = Pal SILO ÷ cadence SILO ; Hr picking = colis picking ÷ cadence du circuit
//  - poste fait (picking et SILO) : « Validat. prélèvement » = C et « Statut activité WM » = C (C/C), ou statut global de prélèvement C
//    B, C/B et C/A = en cours (validation C avec WM B : OT du poste pas tous traités)
//  - Avancement SILO gardé à part (même règle aujourd'hui) pour pouvoir changer la règle SILO seule
let
    Chemin = fxChemin(fxParam("Dossier ou fichier VL06O")),
    Spec = [
        dc = {"Date de chargement"}, dl = {"Date livraison de/à"}, mag = {"Magasin"}, prio = {"Priorité livraison"},
        itin = {"Itinéraire"}, sgp = {"Statut global prélèv"}, vp = {"Validat. prélèvement"}, swm = {"Statut activité WM"},
        liv = {"Livraison"}, poste = {"Poste activité référ", "Poste"}, art = {"Article"}, des = {"Désignation"},
        pk = {"Number of Packages"}, nom = {"Nom réceptionnaire des marchand."}, ville = {"Ville du réceptionnaire"},
        rec = {"Réceptionn.marchand."}
    ],
    Brut =
        if Chemin = "" then #table(Record.FieldNames(Spec), {})
        else
            let
                Fichiers = fxFichiers(Chemin),
                Dernier = if Table.IsEmpty(Fichiers) then error ("VL06O : aucun fichier Excel dans " & Chemin) else Fichiers{0}[Content],
                Classeur = Excel.Workbook(Dernier, null, true),
                Feuille = Table.SelectRows(Classeur, each [Kind] = "Sheet"){0}[Data],
                Lignes = List.Buffer(Table.ToRows(Feuille)),
                H = List.First(List.Select(List.Positions(List.FirstN(Lignes, 50)), (i) =>
                    let n = List.Transform(Lignes{i}, fxNorm) in List.Contains(n, "livraison") and List.Contains(n, "numberofpackages")), null),
                Lu = if H = null then error "VL06O : en-têtes introuvables (colonnes « Livraison » et « Number of Packages » attendues)." else fxPick(Lignes, H, Spec)
            in
                Lu,
    Propre = Table.TransformColumns(Brut, {
        {"dc", fxDate}, {"dl", fxDate}, {"prio", each Number.RoundDown(fxNum(_))}, {"itin", fxText}, {"sgp", fxText},
        {"vp", fxText}, {"swm", fxText}, {"liv", fxText}, {"poste", fxNum}, {"art", fxText}, {"des", fxText}, {"pk", fxNum},
        {"nom", fxText}, {"ville", fxText}, {"rec", fxText},
        {"mag", each let m = fxText(_) in if m <> "" and Text.Select(m, {"0".."9"}) = m then Text.PadStart(m, 4, "0") else m}
    }),
    Postes = Table.SelectRows(Propre, each [liv] <> "" and [pk] <> 0),
    AvecCle = Table.AddColumn(Postes, "ArtNorm", each fxArt([art]), type text),
    JArt = Table.ExpandTableColumn(Table.NestedJoin(AvecCle, {"ArtNorm"}, Table.Buffer(Articles), {"ArtNorm"}, "A", JoinKind.LeftOuter),
        "A", {"UQ/PAL", "Marque", "Format"}, {"uqpal", "marque", "format"}),
    JMlgt = Table.ExpandTableColumn(Table.NestedJoin(JArt, {"ArtNorm"}, Table.Buffer(MLGT), {"ArtNorm"}, "M", JoinKind.LeftOuter),
        "M", {"Emplacement"}, {"empl"}),
    Magasins = Table.TransformColumns(Excel.CurrentWorkbook(){[Name = "tMagasins"]}[Content],
        {{"Magasin", each let m = fxText(_) in if m <> "" and Text.Select(m, {"0".."9"}) = m then Text.PadStart(m, 4, "0") else m}}),
    JMag = Table.ExpandTableColumn(Table.NestedJoin(JMlgt, {"mag"}, Table.Buffer(Magasins), {"Magasin"}, "G", JoinKind.LeftOuter),
        "G", {"Lieu"}, {"lieu"}),
    CadSilo = List.Max({1, fxNum(fxParam("Cadence SILO (pal/h)"))}),
    CadEnt = List.Max({1, fxNum(fxParam("Cadence picking Entrepôt, GMS, Allotie, Interco (colis/h)"))}),
    CadExp = List.Max({1, fxNum(fxParam("Cadence picking Export (colis/h)"))}),
    CadMdd = List.Max({1, fxNum(fxParam("Cadence picking MDD (colis/h)"))}),
    Circuits = [#"1" = "Entrepot", #"2" = "GMS", #"3" = "Export", #"4" = "Allotie", #"6" = "MDD", #"9" = "Interco"],
    MotsInterco = fxListe("tInterco"),
    MotsSansPicking = fxListe("tSansPicking"),
    Calc = Table.FromRecords(List.Transform(Table.ToRecords(Table.Buffer(JMag)), (r) =>
        let
            circuit = Record.FieldOrDefault(Circuits, Text.From(r[prio]), "???"),
            uq = if r[uqpal] = null then 0 else r[uqpal],
            // client sans picking (ex. Portugal) : tout part en palettes SILO, palette incomplète comprise
            sansPick = fxMotCle(r[nom], MotsSansPicking) <> null,
            palSilo = if uq > 0 then (if sansPick then Number.RoundUp(r[pk] / uq) else Number.RoundDown(r[pk] / uq)) else 0,
            colisSilo = if sansPick and uq > 0 then r[pk] else palSilo * uq,
            colisPick = if uq > 0 then r[pk] - colisSilo else 0,
            cad = if circuit = "Export" then CadExp else if circuit = "MDD" then CadMdd else CadEnt,
            mot = fxMotCle(r[nom], MotsInterco),
            interco = r[prio] = 9 or mot <> null
        in
        [
            #"Date chargement" = r[dc],
            Livraison = r[liv],
            Poste = r[poste],
            Article = r[art],
            #"Désignation" = r[des],
            Colis = r[pk],
            #"Priorité" = r[prio],
            Circuit = circuit,
            #"UQ/PAL" = if uq > 0 then uq else null,
            #"Pal SILO" = palSilo,
            #"Colis SILO" = colisSilo,
            #"Colis picking" = colisPick,
            #"Nb pick" = if colisPick > 0 then 1 else 0,
            #"Hr SILO" = palSilo / CadSilo,
            #"Hr picking" = colisPick / cad,
            #"Emplacement picking" = if colisPick > 0 then (r[empl] ?? "") else "",
            #"Statut prélèvement" = r[sgp],
            #"Validation prélèvement" = r[vp],
            // ligne faite : statut global C, ou prélèvement confirmé (C) ET tous les OT créés (statut activité WM = C).
            // Validat. prélèvement = C seul ne suffit pas : elle ne porte que sur les OT déjà créés (cas des palettes Portugal).
            // poste fait (picking et palettes SILO) : validation prélèvement C ET statut activité WM C (C/C) ; WM vide = poste hors WM.
            // B, ou C/B (validation C, WM B), ou C/A = en cours. Statut global de prélèvement C = livraison terminée.
            fait = r[sgp] = "C" or (r[vp] = "C" and (r[swm] = "C" or r[swm] = "")),
            Avancement = if fait then "Fait" else "A faire",
            #"Avancement SILO" = if fait then "Fait" else "A faire",
            #"Statut WM" = r[swm],
            #"Réceptionnaire" = r[nom],
            Ville = r[ville],
            #"Code réceptionnaire" = r[rec],
            Magasin = r[mag],
            Lieu = if r[lieu] <> null then r[lieu] else if r[mag] <> "" then "Mag. " & r[mag] else "",
            #"Itinéraire" = r[itin],
            #"Date livraison" = r[dl],
            #"Sans fiche article" = if uq > 0 then "" else "Oui",
            Interco = if interco then "Oui" else "",
            #"Plateforme interco" = if mot <> null then mot else if interco then "Interco (prio 9)" else "",
            Marque = r[marque] ?? "",
            Format = r[format] ?? ""
        ]),
        type table [
            #"Date chargement" = nullable date, Livraison = text, Poste = number, Article = text, #"Désignation" = text,
            Colis = number, #"Priorité" = number, Circuit = text, #"UQ/PAL" = nullable number, #"Pal SILO" = number,
            #"Colis SILO" = number, #"Colis picking" = number, #"Nb pick" = number, #"Hr SILO" = number, #"Hr picking" = number,
            #"Emplacement picking" = text, #"Statut prélèvement" = text, #"Validation prélèvement" = text, Avancement = text, #"Avancement SILO" = text, #"Statut WM" = text,
            #"Réceptionnaire" = text, Ville = text, #"Code réceptionnaire" = text, Magasin = text, Lieu = text,
            #"Itinéraire" = text, #"Date livraison" = nullable date, #"Sans fiche article" = text, Interco = text,
            #"Plateforme interco" = text, Marque = text, Format = text
        ]),
    Tri = Table.Sort(Calc, {{"Date chargement", Order.Ascending}, {"Livraison", Order.Ascending}, {"Poste", Order.Ascending}})
in
    Tri
