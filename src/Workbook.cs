using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Xml.Linq;

internal sealed class Door
{
    public string Sheet, Part, Building, Number, Floor, Location, Status, Address;
    public bool CanWrite, RepeatedNumber, Ambiguous; public string LocatorKey;

    public string Key
    {
        get { return LocatorKey ?? Workbook.HashText(Sheet.Length + ":" + Sheet + Building.Length + ":" + Building + Number); }
    }

    public bool IsMapped { get { return Status.Equals("Mapped", StringComparison.OrdinalIgnoreCase); } }
    public bool IsUnmapped { get { return Status.Equals("Unmapped", StringComparison.OrdinalIgnoreCase) && CanWrite; } }

    public bool Matches(Door other)
    {
        return other != null && Key == other.Key && Part == other.Part && Address == other.Address && Floor == other.Floor &&
            Location == other.Location && Status == other.Status && CanWrite == other.CanWrite;
    }
}

internal sealed class Workbook
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Package = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly Regex AddressPattern = new Regex(@"^([A-Z]+)[1-9][0-9]*$");
    private static readonly string[] Headers = { "Building Name", "Floor", "Location", "Door Number", "Status" };
    public readonly List<Door> Doors = new List<Door>();

    public static string HashText(string text)
    {
        using (var sha = SHA256.Create())
            return Convert.ToBase64String(sha.ComputeHash(System.Text.Encoding.UTF8.GetBytes(text)))
                .Replace('/', '_').Replace('+', '-').TrimEnd('=');
    }

    public static Workbook Load(string path)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        if (extension != ".xlsm" && extension != ".xlsx")
            throw new InvalidDataException("Choose an Excel .xlsm or .xlsx inventory workbook.");
        using (var file = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (var zip = new ZipArchive(file, ZipArchiveMode.Read))
            return Read(zip);
    }

    private static XDocument ReadPart(ZipArchive zip, string name)
    {
        var entry = zip.GetEntry(name);
        if (entry == null)
            throw new InvalidDataException("The workbook is missing a required Excel component.");
        using (var stream = entry.Open())
        using (var reader = System.Xml.XmlReader.Create(stream, new System.Xml.XmlReaderSettings
        {
            DtdProcessing = System.Xml.DtdProcessing.Prohibit,
            XmlResolver = null
        }))
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    private static string StringValue(XElement element)
    {
        if (element == null) return "";
        return String.Concat(element.Elements(Main + "t").Concat(
            element.Elements(Main + "r").SelectMany(run => run.Elements(Main + "t")))
            .Select(text => text.Value));
    }

    private static string SharedPath(ZipArchive zip)
    {
        var relationship = ReadPart(zip, "xl/_rels/workbook.xml.rels").Root
            .Elements(Package + "Relationship")
            .SingleOrDefault(item => (string)item.Attribute("Type") == Rel.NamespaceName + "/sharedStrings");
        return relationship == null ? null : PartPath(relationship);
    }

    private static string PartPath(XElement relationship)
    {
        if ((string)relationship.Attribute("TargetMode") == "External")
            throw new InvalidDataException("An inventory component points outside the workbook.");
        var root = new Uri("https://workbook.invalid/xl/workbook.xml");
        var target = new Uri(root, (string)relationship.Attribute("Target"));
        if (root.Host != target.Host || root.Scheme != target.Scheme)
            throw new InvalidDataException("An inventory component points outside the workbook.");
        return Uri.UnescapeDataString(target.AbsolutePath.TrimStart('/'));
    }

    private static Workbook Read(ZipArchive zip)
    {
        var workbook = new Workbook();
        var sheets = ReadPart(zip, "xl/workbook.xml").Root.Element(Main + "sheets");
        var relationships = ReadPart(zip, "xl/_rels/workbook.xml.rels").Root
            .Elements(Package + "Relationship").ToDictionary(element => (string)element.Attribute("Id"));
        var sharedPath = SharedPath(zip);
        var strings = sharedPath == null ? new List<string>() : ReadPart(zip, sharedPath).Root
            .Elements(Main + "si").Select(StringValue).ToList();
        bool foundInventory = false;
        foreach (var sheet in sheets.Elements(Main + "sheet"))
        {
            var relationship = relationships[(string)sheet.Attribute(Rel + "id")];
            if ((string)relationship.Attribute("Type") != Rel.NamespaceName + "/worksheet") continue;
            var part = PartPath(relationship);
            var document = ReadPart(zip, part);
            var rows = document.Root.Element(Main + "sheetData").Elements(Main + "row");
            string[] columns = null;
            foreach (var row in rows)
            {
                var cells = row.Elements(Main + "c").ToDictionary(cell =>
                    AddressPattern.Match((string)cell.Attribute("r") ?? "").Groups[1].Value);
                if (columns == null)
                {
                    var labels = cells.Select(pair => new { pair.Key, Text = CellText(pair.Value, strings) }).ToList();
                    var matches = Headers.Select(header => labels.Where(label =>
                        header.Equals(label.Text, StringComparison.OrdinalIgnoreCase)).ToList()).ToList();
                    if (matches.All(match => match.Count == 1))
                    {
                        columns = matches.Select(match => match[0].Key).ToArray();
                        foundInventory = true;
                    }
                    continue;
                }

                var fields = columns.Select(column =>
                {
                    XElement cell;
                    cells.TryGetValue(column, out cell);
                    return cell;
                }).ToArray();
                var values = fields.Select(field => CellText(field, strings)).ToArray();
                if (values[3].Length == 0) continue;

                workbook.Doors.Add(new Door
                {
                    Sheet = (string)sheet.Attribute("name"),
                    Part = part,
                    Building = values[0],
                    Floor = values[1],
                    Location = values[2],
                    Number = values[3],
                    Status = values[4],
                    Address = (string)(fields[4] == null ? null : fields[4].Attribute("r")),
                    CanWrite = fields[4] != null && fields[4].Element(Main + "f") == null &&
                        document.Root.Element(Main + "sheetProtection") == null
                });
            }
        }
        if (!foundInventory)
            throw new InvalidDataException("No inventory sheet has the Building Name, Floor, Location, Door Number and Status headers.");
        foreach (var repeated in workbook.Doors.GroupBy(door => door.Key).Where(group => group.Count() > 1).ToList())
        {
            foreach (var sameLocation in repeated.GroupBy(door => new { Floor = door.Floor.ToUpperInvariant(), Location = door.Location.ToUpperInvariant() }))
            {
                bool ambiguous = sameLocation.Count() > 1;
                foreach (var door in sameLocation)
                {
                    door.RepeatedNumber = true;
                    door.Ambiguous = ambiguous;
                    if (ambiguous) door.CanWrite = false;
                    door.LocatorKey = HashText("repeat:" + repeated.Key + ":" + door.Floor.Length + ":" + door.Floor +
                        door.Location.Length + ":" + door.Location + ":" + (ambiguous ? (door.Address ?? "") : ""));
                }
            }
        }
        return workbook;
    }

    private static string CellText(XElement cell, List<string> strings)
    {
        if (cell == null) return "";
        var type = (string)cell.Attribute("t");
        var value = (string)cell.Element(Main + "v");
        if (type == "s" && value != null)
            return strings[Int32.Parse(value, CultureInfo.InvariantCulture)].Trim();
        return (type == "inlineStr" ? StringValue(cell.Element(Main + "is")) : value ?? "").Trim();
    }

    private static void WriteFreshArchive(ZipArchive input, string path, Dictionary<string, XDocument> updates)
    {
        using (var file = File.Open(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
        {
            // Update mode can reuse flags advertising missing post-data ZIP descriptors.
            // Write every entry to a fresh, seekable archive so the ZIP headers agree with the data.
            using (var output = new ZipArchive(file, ZipArchiveMode.Create, true))
            {
                foreach (var original in input.Entries)
                {
                    var entry = output.CreateEntry(original.FullName, CompressionLevel.Optimal);
                    entry.LastWriteTime = original.LastWriteTime;
                    using (var written = entry.Open())
                    {
                        XDocument revised;
                        if (updates.TryGetValue(original.FullName, out revised))
                            revised.Save(written, SaveOptions.DisableFormatting);
                        else
                            using (var unchanged = original.Open()) unchanged.CopyTo(written);
                    }
                }
            }
            file.Flush(true);
        }
    }

    public static void MarkMapped(string path, Door confirmed, string backupDirectory)
    {
        var temporary = Path.Combine(Path.GetDirectoryName(path), ".gis-" + Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            // Refuse write access while another application holds the workbook open for editing.
            using (var source = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
            {
                Door target;
                using (var zip = new ZipArchive(source, ZipArchiveMode.Read, true))
                {
                    if (zip.Entries.Any(entry => entry.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidDataException("This workbook has a package signature. Edit its status in Excel.");
                    target = Read(zip).Doors.SingleOrDefault(door => door.Key == confirmed.Key);
                    if (!confirmed.Matches(target) || !target.IsUnmapped)
                        throw new InvalidDataException("This door changed in the workbook. Use Reload and check the record again.");
                    WriteFreshArchive(zip, temporary, EditStatus(zip, target));
                }
                using (var zip = ZipFile.OpenRead(temporary))
                {
                    var updated = Read(zip).Doors.Single(door => door.Key == target.Key);
                    if (!updated.IsMapped)
                        throw new InvalidDataException("The edited workbook failed verification.");
                }
                Directory.CreateDirectory(backupDirectory);
                var backup = Path.Combine(backupDirectory, DateTime.Now.ToString("yyyyMMdd-HHmmss") +
                    "-" + Guid.NewGuid().ToString("N").Substring(0, 8) + Path.GetExtension(path));
                source.Position = 0;
                using (var copy = File.Open(backup, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    source.CopyTo(copy);
                    copy.Flush(true);
                }
                File.Replace(temporary, path, null);
            }
        }
        finally
        {
            if (File.Exists(temporary)) File.Delete(temporary);
        }
    }

    private static Dictionary<string, XDocument> EditStatus(ZipArchive zip, Door target)
    {
        var changed = new Dictionary<string, XDocument>(); var sheet = ReadPart(zip, target.Part);
        var cell = sheet.Root.Element(Main + "sheetData").Elements(Main + "row").Elements(Main + "c")
            .Single(element => (string)element.Attribute("r") == target.Address);
        if ((string)cell.Attribute("t") == "s")
        {
            var path = SharedPath(zip);
            var shared = ReadPart(zip, path);
            var items = shared.Root.Elements(Main + "si").ToList();
            var index = items.FindIndex(item => StringValue(item) == "Mapped");
            if (index < 0)
            {
                index = items.Count;
                items.Last().AddAfterSelf(new XElement(Main + "si", new XElement(Main + "t", "Mapped")));
                if (shared.Root.Attribute("uniqueCount") != null)
                    shared.Root.SetAttributeValue("uniqueCount", items.Count + 1);
                changed.Add(path, shared);
            }
            cell.Element(Main + "v").Value = index.ToString(CultureInfo.InvariantCulture);
        }
        else
        {
            cell.SetAttributeValue("t", "inlineStr");
            cell.Elements().Where(element => element.Name == Main + "v" ||
                element.Name == Main + "is").Remove();
            cell.AddFirst(new XElement(Main + "is", new XElement(Main + "t", "Mapped")));
        }
        changed.Add(target.Part, sheet); return changed;
    }
}
