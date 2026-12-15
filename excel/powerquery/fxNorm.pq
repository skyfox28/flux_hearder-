// En-tête normalisé : minuscules, sans accents, lettres et chiffres seulement (« N° DT » -> « ndt »)
(v as any) as text =>
let
    s = Text.Lower(if v = null then "" else Text.From(v)),
    Paires = {{"à", "a"}, {"â", "a"}, {"ä", "a"}, {"á", "a"}, {"é", "e"}, {"è", "e"}, {"ê", "e"}, {"ë", "e"},
              {"î", "i"}, {"ï", "i"}, {"í", "i"}, {"ô", "o"}, {"ö", "o"}, {"ó", "o"}, {"ù", "u"}, {"û", "u"},
              {"ü", "u"}, {"ú", "u"}, {"ç", "c"}, {"ñ", "n"}},
    r = List.Accumulate(Paires, s, (acc, p) => Text.Replace(acc, p{0}, p{1}))
in
    Text.Select(r, {"a".."z", "0".."9"})
