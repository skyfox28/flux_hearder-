// Nombre (vide ou illisible -> 0), accepte la virgule décimale
(v as any) as number =>
let
    r =
        if v = null then 0
        else if Value.Is(v, type number) then v
        else if Value.Is(v, type logical) then (if v then 1 else 0)
        else
            let
                t = Text.Remove(Text.Trim(Text.From(v)), {" ", "#(00A0)"}),
                n = try Number.FromText(Text.Replace(t, ",", "."), "en-US") otherwise 0
            in
                if t = "" then 0 else n
in
    r
