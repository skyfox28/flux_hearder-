// État des sources : fichier lu et date de modification, ou message d'erreur (chemin introuvable, dossier vide…).
// Chargée dans la feuille Paramètres ; le tableau de bord en affiche le résumé.
let
    Info = (source as text, param as text, tous as logical) as record =>
        let
            Chemin = fxChemin(fxParam(param)),
            Essai = try
                let
                    F = fxFichiers(Chemin),
                    N = Table.RowCount(F)
                in
                    if N < 0 then null else [Fichier = if N = 0 then "" else F{0}[Name],
                     Modif = if N = 0 then null else F{0}[#"Date modified"],
                     Nb = N,
                     Etat = if N = 0 then "Aucun fichier Excel dans ce dossier"
                            else if tous then "OK : " & Text.From(N) & " fichiers dans le dossier ; ceux des " & Text.From(fxNum(fxParam("LIKP : extractions lues (jours)"))) & " derniers jours sont lus (le plus récent l'emporte)"
                            else "OK : dernière extraction lue"]
        in
            if Chemin = "" then [Source = source, #"Chemin lu" = "", #"Fichier lu" = "", #"Modifié le" = null, #"Nb fichiers" = 0, État = "Non renseigné"]
            else if Essai[HasError] then [Source = source, #"Chemin lu" = Chemin, #"Fichier lu" = "", #"Modifié le" = null, #"Nb fichiers" = 0,
                                         État = "Erreur : " & Essai[Error][Message]]
            else [Source = source, #"Chemin lu" = Chemin, #"Fichier lu" = Essai[Value][Fichier], #"Modifié le" = Essai[Value][Modif],
                  #"Nb fichiers" = Essai[Value][Nb], État = Essai[Value][Etat]],
    Aff = try Table.RowCount(Affretement) otherwise null,
    Lignes = {
        Info("VL06O", "Dossier ou fichier VL06O", false),
        Info("LIKP", "Dossier ou fichier LIKP", true),
        [Source = "Affrètement (collage)", #"Chemin lu" = "Feuille Collage affrètement", #"Fichier lu" = "", #"Modifié le" = null,
         #"Nb fichiers" = 0,
         État = if Aff = null then "Erreur de lecture du collage" else Text.From(Aff) & " livraisons reconnues"]
    }
in
    Table.FromRecords(Lignes, type table [Source = text, #"Chemin lu" = text, #"Fichier lu" = text, #"Modifié le" = nullable datetime,
        #"Nb fichiers" = number, État = text])
