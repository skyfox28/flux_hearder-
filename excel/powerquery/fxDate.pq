// Date depuis une valeur Excel : date, date-heure, numéro de série ou texte jj/mm/aaaa, jj.mm.aaaa, aaaa-mm-jj
(v as any) as nullable date =>
let
    r =
        if v = null then null
        else if Value.Is(v, type date) then v
        else if Value.Is(v, type datetime) then Date.From(v)
        else if Value.Is(v, type datetimezone) then Date.From(DateTimeZone.RemoveZone(v))
        else if Value.Is(v, type number) then (if v < 20000 or v > 80000 then null else Date.From(Number.RoundDown(v)))
        else
            let
                s = Text.Trim(Text.From(v)),
                s1 = Text.BeforeDelimiter(s & " ", " "),
                p = Text.SplitAny(s1, "/.-"),
                d =
                    if List.Count(p) < 3 then null
                    else if Text.Length(p{0}) = 4 then
                        try #date(Number.From(p{0}), Number.From(p{1}), Number.From(Text.Start(p{2}, 2))) otherwise null
                    else
                        try
                            let y0 = Number.From(Text.Start(p{2}, 4)), y = if y0 < 100 then y0 + 2000 else y0
                            in #date(y, Number.From(p{1}), Number.From(p{0}))
                        otherwise null
            in
                d
in
    r
