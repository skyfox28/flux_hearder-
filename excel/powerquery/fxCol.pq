// Position d'une colonne : d'abord le nom exact (normalisé), sinon un en-tête qui commence par ce nom
(entetes as list, candidats as list) as nullable number =>
let
    H = List.Transform(entetes, fxNorm),
    C = List.Transform(candidats, fxNorm),
    Exact = List.First(List.RemoveNulls(List.Transform(C, (c) => let i = List.PositionOf(H, c) in if i >= 0 then i else null)), null),
    Debut = List.First(List.RemoveNulls(List.Transform(C, (c) =>
        List.First(List.Select(List.Positions(H), (i) => H{i} <> "" and Text.StartsWith(H{i}, c)), null))), null)
in
    if Exact <> null then Exact else Debut
