using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new ExportWindow());
    }
}

internal sealed class ExportWindow : Form
{
    private readonly TextBox workbook = new TextBox { ReadOnly = true };
    private readonly ComboBox sheets = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly TextBox destination = new TextBox { ReadOnly = true };
    private readonly Button chooseWorkbook = new Button { Text = "选择文件…" };
    private readonly Button chooseDestination = new Button { Text = "选择文件夹…" };
    private readonly Button start = new Button { Text = "导出图片", Enabled = false, Width = 116 };
    private readonly Label status = new Label();
    private readonly TextBox details = new TextBox
    {
        ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Both, WordWrap = false,
        BackColor = Color.White, AccessibleName = "导出明细"
    };
    private bool busy;

    internal ExportWindow()
    {
        Text = "Excel 图片批量导出";
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Microsoft YaHei UI", 10);
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(660, 445);
        MinimumSize = SizeFromClientSize(new Size(590, 385));
        BackColor = Color.FromArgb(247, 249, 251);

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, Padding = new Padding(20, 14, 20, 14), ColumnCount = 3, RowCount = 8
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        for (int row = 0; row < 7; row++)
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(layout);

        var title = new Label
        {
            Text = "Excel 图片批量导出", AutoSize = true, Margin = new Padding(0, 3, 0, 6),
            Font = new Font(Font.FontFamily, 16, FontStyle.Bold), ForeColor = Color.FromArgb(25, 53, 62)
        };
        AddFullRow(layout, title, 0);
        AddFullRow(layout, new Label
        {
            Text = "从第 2 行开始，用 A 列的名称保存同行 B 列的图片。",
            AutoSize = true, Margin = new Padding(0, 0, 0, 10)
        }, 1);
        AddField(layout, "Excel 文件", workbook, chooseWorkbook, 2);
        AddField(layout, "工作表", sheets, null, 3);
        AddField(layout, "保存位置", destination, chooseDestination, 4);

        var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, Margin = new Padding(0, 8, 0, 6) };
        start.AutoSize = true;
        start.MinimumSize = new Size(116, 34);
        start.Margin = new Padding(0);
        actions.Controls.Add(start);
        AddFullRow(layout, actions, 5);
        status.AutoSize = true;
        status.Margin = new Padding(0, 0, 0, 6);
        status.Text = "请选择 Excel 文件和图片保存位置。";
        AddFullRow(layout, status, 6);
        details.Dock = DockStyle.Fill;
        details.Margin = new Padding(0);
        AddFullRow(layout, details, 7);

        chooseWorkbook.Click += ChooseWorkbook;
        chooseDestination.Click += ChooseDestination;
        start.Click += Export;
        FormClosing += delegate(object sender, FormClosingEventArgs args)
        {
            if (args.CloseReason == CloseReason.UserClosing) args.Cancel = busy;
        };
        AcceptButton = start;
    }

    private static void AddFullRow(TableLayoutPanel layout, Control control, int row)
    {
        layout.Controls.Add(control, 0, row);
        layout.SetColumnSpan(control, 3);
    }

    private static void AddField(TableLayoutPanel layout, string label, Control field, Button button, int row)
    {
        layout.Controls.Add(new Label
        {
            Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 14, 6)
        }, 0, row);
        field.AccessibleName = label;
        field.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        field.Margin = new Padding(0, 5, 0, 5);
        layout.Controls.Add(field, 1, row);
        if (button != null)
        {
            button.AutoSize = true;
            button.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            button.Margin = new Padding(8, 3, 0, 3);
            layout.Controls.Add(button, 2, row);
        }
    }

    private async void ChooseWorkbook(object sender, EventArgs args)
    {
        using (var dialog = new OpenFileDialog
        {
            Title = "选择要导出图片的 Excel 文件",
            Filter = "Excel 工作簿 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
        })
        {
            if (dialog.ShowDialog(this) != DialogResult.OK) return;
            workbook.Text = dialog.FileName;
        }
        string path = workbook.Text;
        sheets.Items.Clear();
        details.Clear();
        SetBusy(true, "正在读取工作表…");
        try
        {
            var names = await Task.Run(() => WorkbookImages.ReadSheets(path));
            sheets.Items.AddRange(names);
            if (names.Length != 0) sheets.SelectedIndex = 0;
            status.Text = names.Length == 0 ? "文件中没有可读取的工作表。" : "请选择工作表和图片保存位置。";
        }
        catch (Exception error)
        {
            ShowError("读取工作簿失败", error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private void ChooseDestination(object sender, EventArgs args)
    {
        using (var dialog = new FolderBrowserDialog
        {
            Description = "选择要保存导出图片的文件夹", SelectedPath = destination.Text, ShowNewFolderButton = true
        })
        {
            if (dialog.ShowDialog(this) == DialogResult.OK) destination.Text = dialog.SelectedPath;
        }
        SetBusy(false);
    }

    private async void Export(object sender, EventArgs args)
    {
        string path = workbook.Text;
        string sheet = (string)sheets.SelectedItem;
        string folder = destination.Text;
        details.Clear();
        SetBusy(true, "正在导出图片…");
        try
        {
            var result = await Task.Run(() => WorkbookImages.Export(path, sheet, folder));
            status.Text = String.Format("已保存 {0} 张图片，跳过 {1} 行，{2} 张图片导出失败。",
                result.Saved, result.Skipped, result.Failed);
            details.Lines = result.Messages.ToArray();
            if (result.Messages.Count == 0)
                details.Text = "第 2 行起没有找到可以处理的记录。";
        }
        catch (Exception error)
        {
            ShowError("导出未完成", error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private void SetBusy(bool value, string message = null)
    {
        busy = value;
        UseWaitCursor = value;
        chooseWorkbook.Enabled = !value;
        chooseDestination.Enabled = !value;
        sheets.Enabled = !value;
        start.Enabled = !value && sheets.SelectedIndex >= 0 && destination.Text.Length != 0;
        if (message != null) status.Text = message;
    }

    private void ShowError(string summary, Exception error)
    {
        status.Text = summary;
        details.Text = error is InvalidDataException
            ? "请确认文件是有效且未加密的 Excel 工作簿。\r\n" + error.Message
            : error.Message;
    }
}

internal sealed class ExportResult
{
    internal int Saved;
    internal int Skipped;
    internal int Failed;
    internal readonly List<string> Messages = new List<string>();
}

internal sealed class WorkbookImages : IDisposable
{
    private const string WorkbookPart = "xl/workbook.xml";
    private static readonly Regex CellAddress = new Regex(@"^([AB])([1-9][0-9]*)$", RegexOptions.CultureInvariant);
    private static readonly Regex WpsFormula = new Regex(@"^(?:_xlfn\.)?DISPIMG\(\s*""([^""]+)""",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex WindowsDevice = new Regex(@"^(?:CON|PRN|AUX|NUL|(?:COM|LPT)[1-9¹²³])(?:\.|$)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly HashSet<string> ImageExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".dib", ".tif", ".tiff", ".webp", ".ico", ".svg",
        ".emf", ".wmf", ".heic", ".heif", ".avif"
    };
    private static readonly HashSet<char> InvalidNameCharacters = new HashSet<char>(Path.GetInvalidFileNameChars());
    private readonly ZipArchive archive;
    private readonly Dictionary<string, ZipArchiveEntry> entries;
    private readonly XDocument workbook;
    private readonly Dictionary<string, Relationship> workbookRelationships;

    private WorkbookImages(string path)
    {
        var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        try
        {
            archive = new ZipArchive(stream, ZipArchiveMode.Read);
            entries = archive.Entries.ToDictionary(entry => entry.FullName, StringComparer.OrdinalIgnoreCase);
            workbook = ReadXml(WorkbookPart);
            if (workbook == null) throw new InvalidDataException("缺少 Excel 工作簿内容。");
            workbookRelationships = ReadRelationships(WorkbookPart);
        }
        catch
        {
            stream.Dispose();
            throw;
        }
    }

    public void Dispose()
    {
        archive.Dispose();
    }

    internal static string[] ReadSheets(string path)
    {
        using (var book = new WorkbookImages(path))
            return book.Sheets().Select(sheet => Attr(sheet, "name")).ToArray();
    }

    internal static ExportResult Export(string path, string sheetName, string folder)
    {
        if (!Directory.Exists(folder)) throw new DirectoryNotFoundException("保存文件夹不存在，请重新选择。");
        using (var book = new WorkbookImages(path))
        {
            XElement sheet = book.Sheets().FirstOrDefault(item => Attr(item, "name") == sheetName);
            if (sheet == null) throw new InvalidDataException("所选工作表已不存在，请重新选择工作簿。");
            return book.ExportSheet(Related(book.workbookRelationships, RelAttr(sheet, "id"), "worksheet"), folder);
        }
    }

    private IEnumerable<XElement> Sheets()
    {
        return Children(Child(workbook.Root, "sheets"), "sheet")
            .Where(sheet => Related(workbookRelationships, RelAttr(sheet, "id"), "worksheet") != null);
    }

    private ExportResult ExportSheet(string sheetPath, string folder)
    {
        var sheet = ReadXml(sheetPath);
        if (sheet == null) throw new InvalidDataException("无法读取所选工作表。");
        var sharedStrings = Children(Root(ReadXml(WorkbookPartOfType("sharedStrings"))), "si").Select(CellText).ToArray();
        var rows = new SortedDictionary<int, ExportRow>();
        var wps = ReadWpsImages();
        var rich = ReadRichImages();
        foreach (var cell in Children(Child(sheet.Root, "sheetData"), "row").SelectMany(row => Children(row, "c")))
        {
            Match address = CellAddress.Match(Attr(cell, "r") ?? "");
            int rowNumber;
            if (!address.Success || !Int32.TryParse(address.Groups[2].Value, out rowNumber) || rowNumber < 2)
                continue;

            if (address.Groups[1].Value == "A")
            {
                string name = ReadCellName(cell, sharedStrings);
                if (!String.IsNullOrWhiteSpace(name)) GetRow(rows, rowNumber).Name = name;
                continue;
            }

            string formula = Value(Child(cell, "f")) ?? "";
            Match wpsId = WpsFormula.Match(formula);
            string media;
            if (wpsId.Success && wps.TryGetValue(wpsId.Groups[1].Value, out media))
                GetRow(rows, rowNumber).Media.Add(media);
            else if (rich.TryGetValue(Index(Attr(cell, "vm")), out media))
                GetRow(rows, rowNumber).Media.Add(media);
        }
        ReadFloatingImages(sheet.Root, sheetPath, rows);

        var result = new ExportResult();
        foreach (var entry in rows)
        {
            int number = entry.Key;
            ExportRow row = entry.Value;
            if (String.IsNullOrWhiteSpace(row.Name) || row.Media.Count == 0)
            {
                result.Skipped++;
                result.Messages.Add(String.Format("第 {0} 行  跳过 · {1}", number,
                    String.IsNullOrWhiteSpace(row.Name) ? "A 列名称为空" : "B 列未找到可导出的本地图片"));
                continue;
            }
            foreach (string path in row.Media)
            {
                try
                {
                    ZipArchiveEntry media;
                    string extension = Path.GetExtension(path).ToLowerInvariant();
                    if (!ImageExtensions.Contains(extension) || !entries.TryGetValue(path, out media))
                        throw new InvalidDataException("找不到受支持的图片文件。");
                    string saved = SaveImage(media, folder, FileStem(row.Name, extension), extension);
                    result.Saved++;
                    result.Messages.Add(String.Format("第 {0} 行  已保存 · {1}", number, saved));
                }
                catch (Exception error)
                {
                    if (!(error is IOException || error is UnauthorizedAccessException || error is InvalidDataException))
                        throw;
                    result.Failed++;
                    result.Messages.Add(String.Format("第 {0} 行  失败 · {1}", number, error.Message));
                }
            }
        }
        return result;
    }

    private void ReadFloatingImages(XElement sheet, string sheetPath, SortedDictionary<int, ExportRow> rows)
    {
        var sheetRelationships = ReadRelationships(sheetPath);
        foreach (XElement drawing in Children(sheet, "drawing"))
        {
            string path = Related(sheetRelationships, RelAttr(drawing, "id"), "drawing");
            var root = Root(ReadXml(path));
            if (root == null) continue;
            var relationships = ReadRelationships(path);
            foreach (XElement anchor in root.Elements())
            {
                XElement from = Child(anchor, "from");
                int zeroBasedRow = Index(Value(Child(from, "row")));
                if (zeroBasedRow < 1 || zeroBasedRow >= 1048576 || Value(Child(from, "col")) != "1")
                    continue;
                var picture = Child(anchor, "pic");
                string media = PicturePart(picture, relationships);
                if (media != null) GetRow(rows, zeroBasedRow + 1).Media.Add(media);
            }
        }
    }

    private Dictionary<string, string> ReadWpsImages()
    {
        var images = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        string path = WorkbookPartOfType("cellImage") ?? "xl/cellimages.xml";
        var root = Root(ReadXml(path));
        if (root == null) return images;

        var relationships = ReadRelationships(path);
        foreach (var picture in root.Descendants().Where(node => node.Name.LocalName == "pic"))
        {
            string id = Attr(Child(Child(picture, "nvPicPr"), "cNvPr"), "name");
            string media = PicturePart(picture, relationships);
            if (!String.IsNullOrEmpty(id) && media != null) images[id] = media;
        }
        return images;
    }

    private Dictionary<int, string> ReadRichImages()
    {
        var images = new Dictionary<int, string>();
        var metadata = Root(ReadXml(WorkbookPartOfType("sheetMetadata")));
        int type = Array.FindIndex(Children(Child(metadata, "metadataTypes"), "metadataType").ToArray(),
            item => Attr(item, "name") == "XLRICHVALUE") + 1;
        if (type == 0) return images;

        var binds = Children(Children(metadata, "futureMetadata")
            .FirstOrDefault(item => Attr(item, "name") == "XLRICHVALUE"), "bk")
            .Select(item => Index(Attr(item.Descendants().FirstOrDefault(node => node.Name.LocalName == "rvb"), "i"))).ToArray();
        var schema = Root(ReadXml(WorkbookPartOfType("rdRichValueStructure") ?? "xl/richData/rdrichvaluestructure.xml"));
        var imageKeys = Children(schema, "s").Select(item => Attr(item, "t") == "_localImage"
            ? Array.FindIndex(Children(item, "k").ToArray(), key => Attr(key, "n") == "_rvRel:LocalImageIdentifier")
            : -1).ToArray();
        string slotsPart = WorkbookPartOfType("richValueRel") ?? "xl/richData/richValueRel.xml";
        var slotRelationships = ReadRelationships(slotsPart);
        var slots = Children(Root(ReadXml(slotsPart)), "rel")
            .Select(rel => Related(slotRelationships, RelAttr(rel, "id"), "image")).ToArray();
        var data = Root(ReadXml(WorkbookPartOfType("rdRichValue") ?? "xl/richData/rdrichvalue.xml"));
        var media = Children(data, "rv").Select(item =>
        {
            int schemaIndex = Index(Attr(item, "s"));
            if (schemaIndex < 0 || schemaIndex >= imageKeys.Length || imageKeys[schemaIndex] < 0)
                return null;
            int slot = Index(Value(Children(item, "v").ElementAtOrDefault(imageKeys[schemaIndex])));
            return slot >= 0 && slot < slots.Length ? slots[slot] : null;
        }).ToArray();

        int metadataIndex = 0;
        foreach (var block in Children(Child(metadata, "valueMetadata"), "bk"))
        {
            metadataIndex++;
            var link = Children(block, "rc").FirstOrDefault(rc => Index(Attr(rc, "t")) == type);
            int binding = Index(Attr(link, "v"));
            if (binding < 0 || binding >= binds.Length) continue;
            int richIndex = binds[binding];
            if (richIndex >= 0 && richIndex < media.Length && media[richIndex] != null)
                images.Add(metadataIndex, media[richIndex]);
        }
        return images;
    }

    private string WorkbookPartOfType(string role)
    {
        var target = workbookRelationships.Values.FirstOrDefault(rel => rel.Role == role);
        return target == null ? null : target.Path;
    }

    private XDocument ReadXml(string path)
    {
        ZipArchiveEntry entry;
        if (path == null || !entries.TryGetValue(path, out entry)) return null;
        using (var input = entry.Open())
        using (var reader = XmlReader.Create(input, new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null
        }))
            return XDocument.Load(reader);
    }

    private Dictionary<string, Relationship> ReadRelationships(string part)
    {
        int slash = part.LastIndexOf('/') + 1;
        var root = Root(ReadXml(part.Substring(0, slash) + "_rels/" + part.Substring(slash) + ".rels"));
        var relationships = new Dictionary<string, Relationship>(StringComparer.Ordinal);
        var baseUri = new Uri(new Uri("https://workbook.invalid/"), part);
        foreach (XElement rel in Children(root, "Relationship"))
        {
            string id = Attr(rel, "Id");
            string type = Attr(rel, "Type");
            string target = Attr(rel, "Target");
            Uri resolved;
            if (id == null || type == null || String.IsNullOrEmpty(target) ||
                String.Equals(Attr(rel, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase) ||
                !Uri.TryCreate(baseUri, target, out resolved) ||
                resolved.Scheme != baseUri.Scheme || resolved.Authority != baseUri.Authority ||
                resolved.Query.Length != 0 || resolved.Fragment.Length != 0)
                continue;
            relationships[id] = new Relationship
            {
                Role = type.Substring(type.LastIndexOf('/') + 1),
                Path = Uri.UnescapeDataString(resolved.AbsolutePath).TrimStart('/')
            };
        }
        return relationships;
    }

    private static string Related(Dictionary<string, Relationship> relationships, string id, string role)
    {
        Relationship target;
        return id != null && relationships.TryGetValue(id, out target) && target.Role == role ? target.Path : null;
    }

    private static string PicturePart(XElement picture, Dictionary<string, Relationship> relationships)
    {
        var blip = Child(Child(picture, "blipFill"), "blip");
        return Related(relationships, RelAttr(blip, "embed"), "image");
    }

    private static string ReadCellName(XElement cell, string[] sharedStrings)
    {
        string type = Attr(cell, "t");
        string value = Value(Child(cell, "v"));
        if (type == "inlineStr") return CellText(Child(cell, "is"));
        if (type == "s")
        {
            int index = Index(value);
            return index >= 0 && index < sharedStrings.Length ? sharedStrings[index] : null;
        }
        if (type == "e") return null;
        if (type == "b") return value == "1" ? "TRUE" : "FALSE";
        return value;
    }

    private static string CellText(XElement item)
    {
        if (item == null) return null;
        var text = item.Elements().Where(node => node.Name.LocalName == "t" || node.Name.LocalName == "r")
            .Select(node => node.Name.LocalName == "t" ? node.Value : Value(Child(node, "t")));
        return String.Concat(text);
    }

    private static ExportRow GetRow(SortedDictionary<int, ExportRow> rows, int index)
    {
        ExportRow row;
        if (!rows.TryGetValue(index, out row))
        {
            row = new ExportRow();
            rows.Add(index, row);
        }
        return row;
    }

    private static string FileStem(string name, string extension)
    {
        string stem = new String(name.Trim().Select(c => InvalidNameCharacters.Contains(c) ? '_' : c).ToArray()).TrimEnd('.', ' ');
        bool sameExtension = stem.EndsWith(extension, StringComparison.OrdinalIgnoreCase) ||
            ((extension == ".jpg" || extension == ".jpeg") &&
                (stem.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase) || stem.EndsWith(".jpeg", StringComparison.OrdinalIgnoreCase)));
        if (sameExtension)
            stem = Path.GetFileNameWithoutExtension(stem).TrimEnd('.', ' ');
        if (stem.Length == 0) stem = "_";
        if (WindowsDevice.IsMatch(stem)) stem = "_" + stem;
        return stem;
    }

    private static string SaveImage(ZipArchiveEntry media, string folder, string stem, string extension)
    {
        string temporary = Path.Combine(folder, "." + Path.GetRandomFileName() + ".tmp");
        bool ownsTemporary = false;
        try
        {
            using (var input = media.Open())
            using (var output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write))
            {
                ownsTemporary = true;
                input.CopyTo(output);
            }

            // Rename only after the entire image has been written. File.Move preserves an existing destination.
            for (int number = 1; ; number++)
            {
                string suffix = number == 1 ? "" : "_" + number.ToString(CultureInfo.InvariantCulture);
                string fileName = stem + suffix + extension;
                string path = Path.Combine(folder, fileName);
                try
                {
                    File.Move(temporary, path);
                    ownsTemporary = false;
                    return fileName;
                }
                catch (IOException)
                {
                    if (!File.Exists(path) && !Directory.Exists(path)) throw;
                }
            }
        }
        finally
        {
            if (ownsTemporary) File.Delete(temporary);
        }
    }

    private static XElement Root(XDocument document) { return document == null ? null : document.Root; }
    private static string Value(XElement element) { return element == null ? null : element.Value; }
    private static string Attr(XElement element, string name) { return element == null ? null : (string)element.Attribute(name); }
    private static int Index(string value)
    {
        int number;
        return Int32.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out number) ? number : -1;
    }
    private static string RelAttr(XElement element, string name)
    {
        return element == null ? null : (string)element.Attributes().FirstOrDefault(attr =>
            attr.Name.LocalName == name && attr.Name.NamespaceName.EndsWith("/relationships", StringComparison.Ordinal));
    }
    private static XElement Child(XElement element, string name) { return Children(element, name).FirstOrDefault(); }
    private static IEnumerable<XElement> Children(XElement element, string name)
    {
        return element == null ? Enumerable.Empty<XElement>() : element.Elements().Where(node => node.Name.LocalName == name);
    }

    private sealed class ExportRow
    {
        internal string Name;
        internal readonly List<string> Media = new List<string>();
    }
    private sealed class Relationship
    {
        internal string Role;
        internal string Path;
    }
}
