// Texte nettoyé (null -> "")
(v as any) as text => if v = null then "" else Text.Trim(Text.From(v))
