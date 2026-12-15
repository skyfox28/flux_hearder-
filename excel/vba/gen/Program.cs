using System; using System.IO; using System.Linq; using OfficeOpenXml;
// args: sortie.xlsm fichier.bas feuille1 feuille2 ...
var output = args[0]; var bas = File.ReadAllText(args[1]);
var code = string.Join("\r\n", bas.Replace("\r\n", "\n").Split('\n').Where(l => !l.StartsWith("Attribute VB_Name")));
using var p = new ExcelPackage();
foreach (var s in args.Skip(2)) p.Workbook.Worksheets.Add(s);
p.Workbook.CreateVBAProject();
var m = p.Workbook.VbaProject.Modules.AddModule("FluxHebdo");
m.Code = code;
p.SaveAs(new FileInfo(output));
foreach (var w in p.Workbook.Worksheets) Console.WriteLine(w.Name + "\t" + w.CodeModule?.Name);
