#nullable enable
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml;
using System.Xml.Linq;
using System.IO.Compression;

if (args[0] == "--docx")
{
    foreach (var file in args.Skip(1))
    {
        using var candidate = WordprocessingDocument.Open(file, false);
        var issues = new OpenXmlValidator(FileFormatVersions.Office2016).Validate(candidate).ToList();
        foreach (var issue in issues) Console.Error.WriteLine($"{file} {issue.Part?.Uri} {issue.Path?.XPath}: {issue.Description}");
        if (issues.Count > 0) Environment.Exit(1);
        Console.WriteLine($"Open XML SDK DOCX PASS: {file}");
    }
    return;
}

using var doc = WordprocessingDocument.Open(args[0], false);
if (doc.DocumentType != WordprocessingDocumentType.MacroEnabledTemplate || doc.MainDocumentPart?.VbaProjectPart is null) throw new Exception("Not a Word macro template");
// The SDK schema validator does not enforce Word's mandatory supplemental relationship.
using (var zip = ZipFile.OpenRead(args[0]))
{
    var rel = zip.GetEntry("word/_rels/vbaProject.bin.rels") ?? throw new Exception("Missing Word VBA supplemental relationship");
    using var relStream = rel.Open();
    var relations = XDocument.Load(relStream);
    if (!relations.Descendants().Any(e => (string?)e.Attribute("Type") == "http://schemas.microsoft.com/office/2006/relationships/wordVbaData" && (string?)e.Attribute("Target") == "vbaData.xml"))
        throw new Exception("Missing Word VBA supplemental relationship");
    var data = zip.GetEntry("word/vbaData.xml") ?? throw new Exception("Missing Word macro catalog");
    using var dataStream = data.Open();
    var catalog = XDocument.Load(dataStream);
    XNamespace ns = "http://schemas.microsoft.com/office/word/2006/wordml";
    if (!catalog.Descendants(ns + "mcd").Any(e => (string?)e.Attribute(ns + "name") == "STFLicenseBuilder.STFDiagnostics.STF_Diagnose"))
        throw new Exception("Diagnostic macro not registered");
}
var errors = new OpenXmlValidator(FileFormatVersions.Office2016).Validate(doc).ToList();
foreach (var error in errors) Console.Error.WriteLine($"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}");
if (errors.Count > 0) Environment.Exit(1);
Console.WriteLine("Open XML SDK: macro template, VBA relationship, macro catalog and ribbon schema PASS");
