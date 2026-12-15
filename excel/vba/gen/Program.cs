using System; using System.IO; using System.Linq; using System.Text; using OfficeOpenXml;
// VBA stocke le code en Windows-1252 : sans ce fournisseur, .NET écrit de l'UTF-8 et les accents sont abîmés
Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
// args: sortie.xlsm fichier.bas feuille1 feuille2 ...
var output = args[0]; var bas = File.ReadAllText(args[1]);
var code = string.Join("\r\n", bas.Replace("\r\n", "\n").Split('\n').Where(l => !l.StartsWith("Attribute VB_Name")));
using var p = new ExcelPackage();
foreach (var s in args.Skip(2)) p.Workbook.Worksheets.Add(s);
p.Workbook.CreateVBAProject();
// EPPlus prend la page de code du système (UTF-8 sous Linux) ; Excel attend Windows-1252 : on la force
var prop = typeof(OfficeOpenXml.VBA.ExcelVbaProject).GetProperty("CodePage");
var setter = prop.GetSetMethod(true);
if (setter != null) setter.Invoke(p.Workbook.VbaProject, new object[] { 1252 });
else typeof(OfficeOpenXml.VBA.ExcelVbaProject).GetField("<CodePage>k__BackingField", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic).SetValue(p.Workbook.VbaProject, 1252);
Console.Error.WriteLine("CodePage " + p.Workbook.VbaProject.CodePage);
var m = p.Workbook.VbaProject.Modules.AddModule("FluxHebdo");
m.Code = code;
p.SaveAs(new FileInfo(output));
foreach (var w in p.Workbook.Worksheets) Console.WriteLine(w.Name + "\t" + w.CodeModule?.Name);
