// Base affrètement : soit la base Access (paramètres « Base affrètement Access » et « Table ou requête Access »),
// soit le collage dans le tableau « tAffretement » (feuille Collage affrètement).
let
    Spec = [
        date = {"Date enlevement", "Date enlèvement", "Date Enl", "Date"}, liv = {"Livraison", "Liv"}, client = {"CodeClient", "Client"},
        prep = {"Prep"}, affret = {"affret"}, depot = {"Code Depot", "Dépôt"}, transp = {"code transporteur", "Transp", "Code transp"},
        transpNom = {"Nom transporteur", "Nom_Transp"}, nom = {"nom"}, ville = {"ville"}, rue = {"rue"}, rue4 = {"rue 4"},
        cp = {"cp", "Code postal"}, poids = {"Pds brut", "Poids brut"}, poidsTax = {"poids taxable"}, blocs = {"blocs"},
        pal = {"Palettes"}, palEnt = {"NbPalettes_Ent"}, couches = {"NbCouches_Ent"}, cartDet = {"NbColis_Detail", "NbCartons_Detail"},
        cartPk = {"NbCartons_PK"}, comm = {"commentaires", "commentaire"}
    ],
    CheminAccess = fxText(fxParam("Base affrètement Access (optionnel)")),
    TableAccess = fxText(fxParam("Table ou requête Access")),
    Source =
        if CheminAccess = "" then Excel.CurrentWorkbook(){[Name = "tAffretement"]}[Content]
        else Access.Database(File.Contents(CheminAccess)){[Schema = "", Item = TableAccess]}[Data],
    Brut = fxPick({Table.ColumnNames(Source)} & List.Buffer(Table.ToRows(Source)), 0, Spec),
    Vrai = (v as any) as logical => List.Contains({"-1", "1", "oui", "vrai", "true", "x"}, Text.Lower(fxText(v))),
    Transp = Table.Buffer(Excel.CurrentWorkbook(){[Name = "tTransporteurs"]}[Content]),
    NomTransp = (code as text) as text =>
        let R = Table.SelectRows(Transp, each fxText([Code]) = code)
        in if code = "" then "Non affrété" else if Table.IsEmpty(R) then "Transp. " & code else fxText(R{0}[Transporteur]),
    DepotsExt = fxListe("tDepotsExt"),
    ClientsExt = fxListe("tClientsExt"),
    Lignes = List.Transform(Table.ToRecords(Brut), (r) =>
        let
            liv = Text.Remove(fxText(r[liv]), {" "}),
            code = fxText(r[transp]),
            nomT = fxText(r[transpNom]),
            depot = fxText(r[depot]),
            nom = fxText(r[nom])
        in
        [
            LivNorm = let t = Text.TrimStart(liv, "0") in if t = "" then liv else t,
            Livraison = liv,
            #"Date enlèvement" = fxDate(r[date]),
            #"Code transporteur" = code,
            Transporteur = if nomT <> "" then nomT else NomTransp(code),
            #"Code client" = fxText(r[client]),
            Client = nom,
            Ville = fxText(r[ville]),
            CP = fxText(r[cp]),
            Adresse = Text.Combine(List.Select({fxText(r[rue]), fxText(r[rue4])}, each _ <> ""), " · "),
            #"Code dépôt" = depot,
            Palettes = fxNum(r[pal]),
            Blocs = fxNum(r[blocs]),
            #"Pal entières" = fxNum(r[palEnt]),
            Couches = fxNum(r[couches]),
            #"Colis détail" = fxNum(r[cartDet]),
            #"Cartons PK" = fxNum(r[cartPk]),
            #"Poids brut" = fxNum(r[poids]),
            #"Poids taxable" = fxNum(r[poidsTax]),
            Commentaires = fxText(r[comm]),
            #"Affrété" = if Vrai(r[affret]) then "Oui" else "Non",
            #"Prep" = if Vrai(r[prep]) then "Oui" else "Non",
            #"Départ direct" = List.Contains(DepotsExt, depot) or fxMotCle(nom, ClientsExt) <> null
        ]),
    T = Table.FromRecords(Lignes, type table [
        LivNorm = text, Livraison = text, #"Date enlèvement" = nullable date, #"Code transporteur" = text, Transporteur = text,
        #"Code client" = text, Client = text, Ville = text, CP = text, Adresse = text, #"Code dépôt" = text, Palettes = number,
        Blocs = number, #"Pal entières" = number, Couches = number, #"Colis détail" = number, #"Cartons PK" = number,
        #"Poids brut" = number, #"Poids taxable" = number, Commentaires = text, #"Affrété" = text, #"Prep" = text,
        #"Départ direct" = logical]),
    Valides = Table.SelectRows(T, each Text.Length([Livraison]) >= 6 and Text.Select([Livraison], {"0".."9"}) = [Livraison] and [#"Date enlèvement"] <> null),
    Uniques = Table.Distinct(Valides, {"LivNorm"})
in
    Uniques
