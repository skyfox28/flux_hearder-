// Fichiers Excel d'un dossier, du plus récent au plus ancien (fichiers temporaires « ~$ » ignorés).
// Si le chemin désigne directement un fichier Excel, renvoie ce seul fichier.
(chemin as text) as table =>
let
    EstFichier = List.AnyTrue(List.Transform({".xlsx", ".xlsm", ".xlsb", ".xls"}, (x) => Text.EndsWith(Text.Lower(chemin), x))),
    Fichier = () =>
        let
            Nom = List.Last(Text.Split(chemin, "\"))
        in
            #table(type table [Content = binary, Name = text, #"Date modified" = nullable datetime, #"Folder Path" = text],
                {{File.Contents(chemin), Nom, null, Text.Start(chemin, Text.Length(chemin) - Text.Length(Nom))}}),
    Dossier = () =>
        let
            Tous = Folder.Files(chemin),
            Excel = Table.SelectRows(Tous, each
                List.Contains({".xlsx", ".xlsm", ".xlsb", ".xls"}, Text.Lower([Extension]))
                and not Text.StartsWith([Name], "~$")),
            Tri = Table.Sort(Excel, {{"Date modified", Order.Descending}})
        in
            Table.SelectColumns(Tri, {"Content", "Name", "Date modified", "Folder Path"}),
    R = if chemin = "" then error "Chemin vide : renseignez-le dans la feuille Paramètres."
        else if EstFichier then Fichier() else Dossier()
in
    R
