// Majuscules sans espaces : « Plateforme38 » = « PLATEFORME 38 »
(v as any) as text => Text.Upper(Text.Remove(fxText(v), {" ", "#(tab)", "#(00A0)"}))
