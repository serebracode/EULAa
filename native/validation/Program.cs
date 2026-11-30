using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml;
using System.Xml.Linq;
using System.IO.Compression;

using var doc = WordprocessingDocument.Open(args[0], false);
if (doc.DocumentType != WordprocessingDocumentType.MacroEnabledTemplate || doc.MainDocumentPart?.VbaProjectPart is null) throw new Exception("Not a Word macro template");
var errors = new OpenXmlValidator(FileFormatVersions.Office2016).Validate(doc).ToList();
foreach (var error in errors) Console.Error.WriteLine($"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}");
if (errors.Count > 0) Environment.Exit(1);
Console.WriteLine("Open XML SDK: macro template, VBA relationship and ribbon schema PASS");
