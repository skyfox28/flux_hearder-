// Heure « HH:mm » depuis une heure Excel, une fraction de jour ou un texte (« 8h », « 08:30 »)
(v as any) as text =>
let
    deux = (n as number) as text => Text.PadStart(Text.From(n), 2, "0"),
    r =
        if v = null then ""
        else if Value.Is(v, type time) then Time.ToText(v, "HH:mm")
        else if Value.Is(v, type datetime) then Time.ToText(Time.From(v), "HH:mm")
        else if Value.Is(v, type number) then
            (if v >= 0 and v < 1 then
                let mn = Number.Round(v * 1440) in deux(Number.IntegerDivide(mn, 60)) & ":" & deux(Number.Mod(mn, 60))
            else "")
        else
            let
                s = Text.Lower(Text.From(v)),
                p = Text.SplitAny(s, "h:"),
                t0 = Text.Trim(p{0}),
                d2 = Text.End(t0, 2),
                hh = if Text.Select(d2, {"0".."9"}) = d2 then d2 else Text.End(t0, 1),
                mmRaw = if List.Count(p) > 1 then Text.Start(Text.TrimStart(p{1}), 2) else "",
                mm = if Text.Length(mmRaw) = 2 and Text.Select(mmRaw, {"0".."9"}) = mmRaw then mmRaw else "00"
            in
                if List.Count(p) < 2 or hh = "" or Text.Select(hh, {"0".."9"}) <> hh then ""
                else deux(Number.From(hh)) & ":" & mm
in
    r
