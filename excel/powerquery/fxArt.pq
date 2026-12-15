// Code article sans zéros de tête (000000000000278710 = 278710)
(v as any) as text =>
let
    s = fxText(v),
    r =
        if s <> "" and Text.Select(s, {"0".."9"}) = s then
            (let t = Text.TrimStart(s, "0") in if t = "" then "0" else t)
        else
            Text.Upper(s)
in
    r
