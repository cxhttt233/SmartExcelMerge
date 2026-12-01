using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;

namespace ExcelMerge
{
    /// <summary>
    /// Reads OOXML workbooks as cell content only. It deliberately does not open
    /// styles.xml, so large or bloated formatting tables cannot dominate comparison startup.
    /// </summary>
    internal static class XlsxContentReader
    {
        private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string OfficeRelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRelationshipNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";

        private sealed class SheetPart
        {
            public string Name;
            public string Path;
        }

        private sealed class WorkbookParts
        {
            public string WorkbookPath;
            public string SharedStringsPath;
            public List<SheetPart> Sheets = new List<SheetPart>();
        }

        internal static bool Supports(string path)
        {
            var extension = Path.GetExtension(path);
            return string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase)
                || string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase)
                || string.Equals(extension, ".xltx", StringComparison.OrdinalIgnoreCase)
                || string.Equals(extension, ".xltm", StringComparison.OrdinalIgnoreCase);
        }

        internal static IEnumerable<string> ReadSheetNames(string path)
        {
            using (var archive = OpenArchive(path))
            {
                return ReadWorkbookParts(archive).Sheets.Select(sheet => sheet.Name).ToArray();
            }
        }

        internal static ExcelWorkbook ReadWorkbook(string path, ExcelSheetReadConfig config)
        {
            config = config ?? new ExcelSheetReadConfig();
            var workbook = new ExcelWorkbook();

            using (var archive = OpenArchive(path))
            {
                var parts = ReadWorkbookParts(archive);
                var sharedStrings = ReadSharedStrings(archive, parts.SharedStringsPath);
                ComparisonTelemetry.Report("xlsx.content_only.begin sheets=" + parts.Sheets.Count
                    + " shared_strings=" + sharedStrings.Count);

                foreach (var sheetPart in parts.Sheets)
                {
                    var entry = archive.GetEntry(sheetPart.Path);
                    if (entry == null)
                        throw new InvalidDataException("工作表 XML 不存在：" + sheetPart.Path);

                    List<ExcelRow> rows;
                    using (var stream = entry.Open())
                    {
                        rows = ReadRows(stream, sharedStrings);
                    }

                    var sheet = ExcelSheet.CreateFromRows(rows, config);
                    workbook.Sheets.Add(sheetPart.Name, sheet);
                    ComparisonTelemetry.Report("xlsx.content_only.sheet name=" + sheetPart.Name
                        + " rows=" + sheet.Rows.Count);
                }
            }

            ComparisonTelemetry.Report("xlsx.content_only.done sheets=" + workbook.Sheets.Count);
            return workbook;
        }

        private static ZipArchive OpenArchive(string path)
        {
            var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            try
            {
                return new ZipArchive(stream, ZipArchiveMode.Read, false);
            }
            catch
            {
                stream.Dispose();
                throw;
            }
        }

        private static WorkbookParts ReadWorkbookParts(ZipArchive archive)
        {
            var rootRelationships = ReadRelationships(archive, "_rels/.rels");
            var officeDocument = rootRelationships.Values.FirstOrDefault(
                relationship => relationship.Type.EndsWith("/officeDocument", StringComparison.OrdinalIgnoreCase));

            var workbookPath = officeDocument == null
                ? "xl/workbook.xml"
                : ResolvePartPath(string.Empty, officeDocument.Target);

            var workbookDocument = ReadDocument(archive, workbookPath);
            var workbookRelationshipsPath = GetRelationshipsPath(workbookPath);
            var workbookRelationships = ReadRelationships(archive, workbookRelationshipsPath);
            var relationshipNamespace = XNamespace.Get(OfficeRelationshipNamespace);
            var spreadsheetNamespace = XNamespace.Get(SpreadsheetNamespace);

            var parts = new WorkbookParts { WorkbookPath = workbookPath };
            var sharedStringsRelationship = workbookRelationships.Values.FirstOrDefault(
                relationship => relationship.Type.EndsWith("/sharedStrings", StringComparison.OrdinalIgnoreCase));
            if (sharedStringsRelationship != null)
                parts.SharedStringsPath = ResolvePartPath(workbookPath, sharedStringsRelationship.Target);

            var sheetsElement = workbookDocument.Root == null
                ? null
                : workbookDocument.Root.Element(spreadsheetNamespace + "sheets");

            if (sheetsElement == null)
                return parts;

            foreach (var sheet in sheetsElement.Elements(spreadsheetNamespace + "sheet"))
            {
                var name = (string)sheet.Attribute("name") ?? string.Empty;
                var relationshipId = (string)sheet.Attribute(relationshipNamespace + "id");
                RelationshipPart relationship;
                if (string.IsNullOrEmpty(relationshipId)
                    || !workbookRelationships.TryGetValue(relationshipId, out relationship))
                    throw new InvalidDataException("工作表关系缺失：" + name);

                parts.Sheets.Add(new SheetPart
                {
                    Name = name,
                    Path = ResolvePartPath(workbookPath, relationship.Target)
                });
            }

            return parts;
        }

        private sealed class RelationshipPart
        {
            public string Type;
            public string Target;
        }

        private static Dictionary<string, RelationshipPart> ReadRelationships(ZipArchive archive, string path)
        {
            var entry = archive.GetEntry(path);
            var result = new Dictionary<string, RelationshipPart>(StringComparer.Ordinal);
            if (entry == null)
                return result;

            var document = ReadDocument(entry);
            var relationshipNamespace = XNamespace.Get(PackageRelationshipNamespace);
            foreach (var relationship in document.Descendants(relationshipNamespace + "Relationship"))
            {
                var id = (string)relationship.Attribute("Id");
                var type = (string)relationship.Attribute("Type");
                var target = (string)relationship.Attribute("Target");
                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                {
                    result[id] = new RelationshipPart
                    {
                        Type = type ?? string.Empty,
                        Target = target
                    };
                }
            }

            return result;
        }

        private static string GetRelationshipsPath(string partPath)
        {
            var separator = partPath.LastIndexOf('/');
            var directory = separator < 0 ? string.Empty : partPath.Substring(0, separator + 1);
            var fileName = separator < 0 ? partPath : partPath.Substring(separator + 1);
            return directory + "_rels/" + fileName + ".rels";
        }

        private static string ResolvePartPath(string sourcePartPath, string target)
        {
            target = (target ?? string.Empty).Replace('\\', '/');
            var combined = target.StartsWith("/", StringComparison.Ordinal)
                ? target.TrimStart('/')
                : (string.IsNullOrEmpty(sourcePartPath)
                    ? target
                    : sourcePartPath.Substring(0, sourcePartPath.LastIndexOf('/') + 1) + target);

            var segments = new List<string>();
            foreach (var segment in combined.Split('/'))
            {
                if (segment.Length == 0 || segment == ".")
                    continue;
                if (segment == "..")
                {
                    if (segments.Count > 0)
                        segments.RemoveAt(segments.Count - 1);
                }
                else
                {
                    segments.Add(segment);
                }
            }

            return string.Join("/", segments);
        }

        private static XDocument ReadDocument(ZipArchive archive, string path)
        {
            var entry = archive.GetEntry(path);
            if (entry == null)
                throw new InvalidDataException("Excel 工作簿部件不存在：" + path);
            return ReadDocument(entry);
        }

        private static XDocument ReadDocument(ZipArchiveEntry entry)
        {
            using (var stream = entry.Open())
            {
                return XDocument.Load(stream, LoadOptions.None);
            }
        }

        private static List<string> ReadSharedStrings(ZipArchive archive, string path)
        {
            var values = new List<string>();
            if (string.IsNullOrEmpty(path))
                return values;

            var entry = archive.GetEntry(path);
            if (entry == null)
                return values;

            var settings = CreateXmlReaderSettings();
            var spreadsheetNamespace = XNamespace.Get(SpreadsheetNamespace);
            using (var stream = entry.Open())
            using (var reader = XmlReader.Create(stream, settings))
            {
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "si")
                        continue;

                    XElement item;
                    using (var subtree = reader.ReadSubtree())
                        item = XElement.Load(subtree);

                    var text = string.Concat(item.Descendants(spreadsheetNamespace + "t")
                        .Where(node => !node.Ancestors(spreadsheetNamespace + "rPh").Any())
                        .Select(node => node.Value));
                    values.Add(text);
                }
            }

            return values;
        }

        private static List<ExcelRow> ReadRows(Stream stream, IList<string> sharedStrings)
        {
            var rows = new List<ExcelRow>();
            var settings = CreateXmlReaderSettings();
            var spreadsheetNamespace = XNamespace.Get(SpreadsheetNamespace);
            var fallbackRowIndex = 0;

            using (var reader = XmlReader.Create(stream, settings))
            {
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "row")
                        continue;

                    XElement rowElement;
                    using (var subtree = reader.ReadSubtree())
                        rowElement = XElement.Load(subtree);

                    int rowNumber;
                    var rowReference = (string)rowElement.Attribute("r");
                    var originalRowIndex = int.TryParse(rowReference, NumberStyles.Integer,
                        CultureInfo.InvariantCulture, out rowNumber) && rowNumber > 0
                        ? rowNumber - 1
                        : fallbackRowIndex;
                    fallbackRowIndex = originalRowIndex + 1;

                    var values = new SortedDictionary<int, string>();
                    var nextColumnIndex = 0;
                    var maxColumnIndex = -1;

                    foreach (var cell in rowElement.Elements(spreadsheetNamespace + "c"))
                    {
                        var cellReference = (string)cell.Attribute("r");
                        var columnIndex = GetColumnIndex(cellReference);
                        if (columnIndex < 0)
                            columnIndex = nextColumnIndex;
                        nextColumnIndex = columnIndex + 1;

                        var value = ReadCellValue(cell, sharedStrings, spreadsheetNamespace);
                        // Empty formatting-only cells are intentionally omitted.
                        if (!string.IsNullOrEmpty(value))
                        {
                            values[columnIndex] = value;
                            maxColumnIndex = Math.Max(maxColumnIndex, columnIndex);
                        }
                    }

                    var cells = new List<ExcelCell>(maxColumnIndex + 1);
                    for (var columnIndex = 0; columnIndex <= maxColumnIndex; columnIndex++)
                    {
                        string value;
                        if (!values.TryGetValue(columnIndex, out value))
                            value = string.Empty;
                        cells.Add(new ExcelCell(value, columnIndex, originalRowIndex));
                    }

                    rows.Add(new ExcelRow(rows.Count, cells));
                }
            }

            return rows;
        }

        private static int GetColumnIndex(string cellReference)
        {
            if (string.IsNullOrEmpty(cellReference))
                return -1;

            var column = 0;
            var found = false;
            foreach (var character in cellReference)
            {
                if (character >= 'a' && character <= 'z')
                {
                    column = column * 26 + character - 'a' + 1;
                    found = true;
                }
                else if (character >= 'A' && character <= 'Z')
                {
                    column = column * 26 + character - 'A' + 1;
                    found = true;
                }
                else
                {
                    break;
                }
            }

            return found ? column - 1 : -1;
        }

        private static string ReadCellValue(XElement cell, IList<string> sharedStrings, XNamespace spreadsheetNamespace)
        {
            var type = (string)cell.Attribute("t");
            var valueElement = cell.Element(spreadsheetNamespace + "v");
            var rawValue = valueElement == null ? string.Empty : valueElement.Value;

            if (string.Equals(type, "inlineStr", StringComparison.Ordinal))
            {
                var inlineString = cell.Element(spreadsheetNamespace + "is");
                if (inlineString == null)
                    return string.Empty;
                return string.Concat(inlineString.Descendants(spreadsheetNamespace + "t")
                    .Where(node => !node.Ancestors(spreadsheetNamespace + "rPh").Any())
                    .Select(node => node.Value));
            }

            if (string.Equals(type, "s", StringComparison.Ordinal))
            {
                int index;
                if (int.TryParse(rawValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out index)
                    && index >= 0 && index < sharedStrings.Count)
                    return sharedStrings[index];
                return string.Empty;
            }

            if (string.Equals(type, "b", StringComparison.Ordinal))
                return rawValue == "1" ? bool.TrueString : bool.FalseString;

            if (string.Equals(type, "str", StringComparison.Ordinal)
                || string.Equals(type, "e", StringComparison.Ordinal)
                || string.Equals(type, "d", StringComparison.Ordinal))
                return rawValue;

            double number;
            if (double.TryParse(rawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out number))
                return number.ToString(CultureInfo.CurrentCulture);

            return rawValue;
        }

        private static XmlReaderSettings CreateXmlReaderSettings()
        {
            return new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                CloseInput = false
            };
        }
    }
}
