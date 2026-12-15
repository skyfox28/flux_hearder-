// Premier mot-clé contenu dans le nom (comparaison sans espaces ni casse), sinon null
(nom as any, cles as list) as nullable text =>
let
    u = fxCompact(nom)
in
    List.First(List.Select(cles, (k) => fxCompact(k) <> "" and Text.Contains(u, fxCompact(k))), null)
