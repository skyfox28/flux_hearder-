// Chemin complet : un chemin qui commence par une lettre de lecteur (C:\…) ou par \\ est gardé tel quel,
// sinon il est ajouté à la « Racine des dossiers synchronisés » (ex. C:\Users\moi\ + MC CORMICK & COMPANY INC\…).
// Les guillemets de « Copier en tant que chemin d'accès » sont retirés.
(p as any) as text =>
let
    t = Text.Trim(Text.Trim(fxText(p)), {"""", " "}),
    Racine = Text.Trim(Text.Trim(fxText(fxParam("Racine des dossiers synchronisés"))), {"""", " "}),
    Absolu = Text.Middle(t, 1, 1) = ":" or Text.StartsWith(t, "\\"),
    r =
        if t = "" then ""
        else if Absolu then t
        else (if Text.EndsWith(Racine, "\") then Racine else Racine & "\") & Text.TrimStart(t, "\")
in
    r
