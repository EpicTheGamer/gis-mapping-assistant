using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;

internal sealed class Progress
{
    public string View { get; set; }
    public string Selected { get; set; }
    public Dictionary<string, string> Flags { get; set; } public Dictionary<string, string> Notes { get; set; }

    public Progress()
    {
        View = "Queue";
        Flags = new Dictionary<string, string>(); Notes = new Dictionary<string, string>();
    }

    public Progress Copy()
    {
        return new Progress { View = View, Selected = Selected, Flags = new Dictionary<string, string>(Flags), Notes = new Dictionary<string, string>(Notes) };
    }

    public void SaveFlag(Door door, string action, string note)
    {
        Flags[door.Key] = action;
        note = (note ?? "").Trim();
        if (note.Length == 0 && action == "Unlocatable")
            note = "Could not locate a candidate on the map.";
        if (note.Length == 0) Notes.Remove(door.Key);
        else Notes[door.Key] = note;
    }

    public string Group(Door door)
    {
        string flag;
        return Flags.TryGetValue(door.Key, out flag) ? flag : "Queue";
    }

    public static string DirectoryFor(string root, string workbook)
    {
        return Path.Combine(root, Workbook.HashText(Path.GetFullPath(workbook).ToUpperInvariant()));
    }

    public static Progress Load(string directory)
    {
        var path = Path.Combine(directory, "progress.json");
        var saved = File.Exists(path) ?
            new JavaScriptSerializer().Deserialize<Progress>(File.ReadAllText(path)) : new Progress();
        if (saved.Flags == null) saved.Flags = new Dictionary<string, string>();
        if (saved.Notes == null) saved.Notes = new Dictionary<string, string>();
        return saved;
    }

    public void Save(string directory)
    {
        SaveFile(Path.Combine(directory, "progress.json"), new JavaScriptSerializer().Serialize(this));
    }

    public static void SaveFile(string path, string text)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        var temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var stream = File.Open(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                var data = Encoding.UTF8.GetBytes(text);
                stream.Write(data, 0, data.Length);
                stream.Flush(true);
            }
            if (File.Exists(path)) File.Replace(temp, path, null);
            else File.Move(temp, path);
        }
        finally
        {
            if (File.Exists(temp)) File.Delete(temp);
        }
    }
}

internal sealed class Assistant : Form
{
    private static readonly Color Ink = Color.FromArgb(22, 37, 53);
    private static readonly Color Muted = Color.FromArgb(69, 88, 106);
    private static readonly Color Accent = Color.FromArgb(12, 92, 82);
    private static readonly Color Line = Color.FromArgb(202, 214, 222);
    private static readonly Color Surface = Color.FromArgb(239, 245, 247);
    private readonly string root;
    private readonly string recent;
    private readonly Label fileLabel = new Label();
    private readonly Label totals = new Label();
    private readonly Label number = new Label();
    private readonly Label floor = new Label();
    private readonly Label location = new Label();
    private readonly Label building = new Label();
    private readonly Label clipboard = new Label();
    private readonly Label notice = new Label();
    private readonly TextBox rowNote = new TextBox { Dock = DockStyle.Fill, Multiline = true, MaxLength = 500, ScrollBars = ScrollBars.Vertical, AccessibleName = "Review note" };
    private readonly bool copyDuringTest;
    private readonly ComboBox view = new ComboBox();
    private readonly Button browse = MakeButton("Open workbook", 124);
    private readonly Button reload = MakeButton("Reload", 74);
    private readonly Button copy = MakeButton("Copy number", 106);
    private readonly Button mapped = MakeButton("Mark mapped", 115, true);
    private readonly Button skip = MakeButton("Skip", 65);
    private readonly Button unlocatable = MakeButton("Flag unlocatable", 130);
    private readonly Button next = MakeButton("Next", 65);
    private readonly System.Windows.Forms.Timer advanceTimer = new System.Windows.Forms.Timer();
    private string path, progressDirectory;
    private Workbook workbook;
    private Progress progress;
    private Door current;
    private bool settingView;

    public Assistant(string localRoot, string initialPath, bool useClipboard = true)
    {
        root = localRoot; copyDuringTest = useClipboard;
        recent = Path.Combine(root, "last-workbook.txt");
        Text = "GIS Mapping Assistant | Excel-safe";
        Font = new Font("Segoe UI", 10);
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(660, 620);
        MinimumSize = new Size(620, 656);
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.White;
        ForeColor = Ink;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(28, 21, 28, 12),
            ColumnCount = 1, RowCount = 8
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (int height in new[] { 40, 43, 37, 42 })
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 49));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 60));
        Controls.Add(layout);

        var title = new Label();
        StyleLabel(title, 22, FontStyle.Bold, Ink, ContentAlignment.MiddleLeft);
        title.Text = "GIS Mapping Assistant";
        layout.Controls.Add(title, 0, 0);

        var toolbar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, Margin = Padding.Empty };
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 82));
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 124));
        StyleLabel(fileLabel, 10, FontStyle.Regular, Ink, ContentAlignment.MiddleLeft);
        fileLabel.AccessibleName = "Current workbook";
        toolbar.Controls.Add(fileLabel, 0, 0);
        toolbar.Controls.Add(reload, 1, 0);
        toolbar.Controls.Add(browse, 2, 0);
        layout.Controls.Add(toolbar, 0, 1);

        StyleLabel(totals, 10, FontStyle.Regular, Muted, ContentAlignment.MiddleLeft);
        totals.Margin = new Padding(0, 0, 0, 7);
        layout.Controls.Add(totals, 0, 2);

        var navigation = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, WrapContents = false };
        var viewLabel = new Label { Text = "Show", AutoSize = true, Margin = new Padding(0, 8, 12, 0) };
        view.DropDownStyle = ComboBoxStyle.DropDownList;
        view.Items.AddRange(new object[] { "Queue", "Skipped", "Unlocatable" });
        view.Width = 170;
        view.Margin = new Padding(0, 4, 8, 0);
        view.AccessibleName = "Door list";
        navigation.Controls.Add(viewLabel);
        navigation.Controls.Add(view);
        navigation.Controls.Add(next);
        layout.Controls.Add(navigation, 0, 3);

        var card = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, BackColor = Surface, Padding = new Padding(18, 11, 18, 8),
            ColumnCount = 2, RowCount = 7, Margin = Padding.Empty
        };
        card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        card.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 113));
        foreach (int height in new[] { 25, 46, 24, 34, 24 })
            card.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
        card.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        card.RowStyles.Add(new RowStyle(SizeType.Absolute, 23));
        StyleLabel(building, 9, FontStyle.Regular, Muted, ContentAlignment.MiddleLeft);
        AddWide(card, building, 0);
        StyleLabel(number, 23, FontStyle.Bold, Ink, ContentAlignment.MiddleLeft);
        number.AccessibleName = "Door number";
        card.Controls.Add(number, 0, 1);
        copy.Anchor = AnchorStyles.Right;
        card.Controls.Add(copy, 1, 1);
        AddWide(card, Caption("FLOOR"), 2);
        StyleLabel(floor, 14, FontStyle.Bold, Ink, ContentAlignment.MiddleLeft);
        floor.AccessibleName = "Floor";
        AddWide(card, floor, 3);
        AddWide(card, Caption("LOCATION"), 4);
        StyleLabel(location, 13, FontStyle.Regular, Ink, ContentAlignment.TopLeft);
        location.AutoEllipsis = false;
        location.AccessibleName = "Location";
        AddWide(card, location, 5);
        StyleLabel(clipboard, 9, FontStyle.Regular, Accent, ContentAlignment.MiddleLeft);
        AddWide(card, clipboard, 6);
        layout.Controls.Add(card, 0, 4);

        var notePanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Margin = new Padding(0, 8, 0, 0) };
        notePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 144));
        notePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        var noteLabel = new Label { Text = "Skip / flag note", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
        notePanel.Controls.Add(noteLabel, 0, 0);
        notePanel.Controls.Add(rowNote, 1, 0);
        layout.Controls.Add(notePanel, 0, 5);

        var actions = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill, WrapContents = false, Margin = new Padding(0, 11, 0, 0)
        };
        actions.Controls.Add(mapped);
        actions.Controls.Add(skip);
        actions.Controls.Add(unlocatable);
        layout.Controls.Add(actions, 0, 6);
        StyleLabel(notice, 10, FontStyle.Regular, Muted, ContentAlignment.TopLeft);
        notice.AutoEllipsis = false;
        notice.Margin = new Padding(0, 6, 0, 0);
        layout.Controls.Add(notice, 0, 7);

        advanceTimer.Interval = Math.Max(350, SystemInformation.DoubleClickTime);
        advanceTimer.Tick += delegate
        {
            advanceTimer.Stop();
            mapped.Enabled = current != null;
        };
        browse.Click += delegate { Browse(); };
        reload.Click += delegate { if (path != null) Open(path); };
        copy.Click += delegate { CopyNumber(); };
        mapped.Click += delegate { ApplyAction("Mapped"); };
        skip.Click += delegate { ApplyAction("Skipped"); };
        unlocatable.Click += delegate { ApplyAction("Unlocatable"); };
        next.Click += delegate { ChangeView(progress.View, true); };
        view.SelectedIndexChanged += delegate
        {
            if (!settingView && view.SelectedItem != null) ChangeView((string)view.SelectedItem, false);
        };
        Shown += delegate
        {
            Render();
            try
            {
                if (initialPath != null) Open(initialPath);
                else if (File.Exists(recent))
                {
                    var previous = File.ReadAllText(recent);
                    if (File.Exists(previous)) Open(previous);
                    else
                    {
                        LogFailure("remembered-workbook-missing", new FileNotFoundException());
                        SetNotice("The last workbook moved or was removed. Click Open workbook to choose the current one.");
                    }
                }
            }
            catch (Exception error) { SetNotice(error.Message, true); }
        };
        FormClosed += delegate { advanceTimer.Dispose(); };
    }

    private static Button MakeButton(string text, int width, bool primary = false)
    {
        var button = new Button
        {
            Text = text, Width = width, Height = 34, FlatStyle = FlatStyle.Flat,
            BackColor = primary ? Accent : Color.White, ForeColor = primary ? Color.White : Ink,
            Margin = new Padding(0, 0, 8, 0), UseVisualStyleBackColor = false
        };
        button.FlatAppearance.BorderColor = primary ? Accent : Line;
        return button;
    }

    private static void StyleLabel(Label label, float size, FontStyle style, Color color, ContentAlignment align)
    {
        label.Dock = DockStyle.Fill;
        label.Font = new Font("Segoe UI", size, style);
        label.ForeColor = color;
        label.TextAlign = align;
        label.AutoEllipsis = true;
        label.Margin = Padding.Empty;
    }

    private static Label Caption(string text)
    {
        var label = new Label { Text = text };
        StyleLabel(label, 9, FontStyle.Bold, Muted, ContentAlignment.MiddleLeft);
        return label;
    }

    private static void AddWide(TableLayoutPanel layout, Control control, int row)
    {
        layout.Controls.Add(control, 0, row);
        layout.SetColumnSpan(control, 2);
    }

    private void Browse()
    {
        using (var dialog = new OpenFileDialog
        {
            Filter = "Excel workbooks (*.xlsm;*.xlsx)|*.xlsm;*.xlsx",
            Title = "Open a door inventory workbook", CheckFileExists = true
        })
        {
            if (path != null) dialog.InitialDirectory = Path.GetDirectoryName(path);
            else
            {
                var suppliedFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                    "Downloads", "GIS Mapping Assistant Portfolio");
                if (Directory.Exists(suppliedFolder)) dialog.InitialDirectory = suppliedFolder;
            }
            if (dialog.ShowDialog(this) == DialogResult.OK) Open(dialog.FileName);
        }
    }

    private void Open(string selectedPath)
    {
        try
        {
            selectedPath = Path.GetFullPath(selectedPath);
            var loaded = Workbook.Load(selectedPath);
            var directory = Progress.DirectoryFor(root, selectedPath);
            var saved = Progress.Load(directory);
            Progress.SaveFile(recent, selectedPath);
            path = selectedPath;
            progressDirectory = directory;
            workbook = loaded;
            progress = saved;
            SetNotice("Paste the door number into GIS. After placing the door, click Mark mapped.");
            Render();
        }
        catch (Exception error) { LogFailure("open", error); SetNotice("Could not open the workbook. " + error.Message, true); }
    }

    private List<Door> DoorsIn(Workbook book, Progress state)
    {
        return book.Doors.Where(door => door.IsUnmapped && state.Group(door) == state.View).ToList();
    }

    private void ChangeView(string group, bool advance)
    {
        if (workbook == null) return;
        var updated = progress.Copy();
        updated.View = group;
        var available = DoorsIn(workbook, updated);
        int index = advance ? available.FindIndex(door => door.Key == progress.Selected) + 1 : 0;
        updated.Selected = available.Count == 0 ? null : available[index % available.Count].Key;
        try
        {
            updated.Save(progressDirectory);
            progress = updated;
            SetNotice("");
            Render();
        }
        catch (Exception error)
        {
            Render();
            SetNotice("Could not save your selection. " + error.Message, true);
        }
    }

    private void ApplyAction(string action)
    {
        if (current == null) return;
        var confirmed = current;
        var updated = progress.Copy();
        bool committed = false;
        try
        {
            var latest = Workbook.Load(path);
            var matching = latest.Doors.SingleOrDefault(door => door.Key == confirmed.Key);
            if (!confirmed.Matches(matching))
                throw new InvalidDataException("This door changed. Use Reload and check its details before continuing.");
            if (action == "Mapped")
            {
                Workbook.MarkMapped(path, confirmed, Path.Combine(progressDirectory, "Backups"));
                committed = true;
                matching.Status = "Mapped";
                updated.Flags.Remove(confirmed.Key);
            }
            else
            {
                updated.SaveFlag(confirmed, action, rowNote.Text);
            }
            updated.Selected = DoorsIn(latest, updated).Select(door => door.Key).FirstOrDefault();
            try { updated.Save(progressDirectory); }
            finally
            {
                if (committed)
                {
                    workbook = latest;
                    progress = updated;
                }
            }
            workbook = latest;
            progress = updated;
            SetNotice(action == "Mapped" ? "Marked " + confirmed.Number + " as mapped in the workbook." :
                (action == "Skipped" ? "Skipped " + confirmed.Number : "Flagged " + confirmed.Number + " as unlocatable") + ".");
            advanceTimer.Stop();
            advanceTimer.Start();
            Render();
            if (copy.Enabled) copy.Focus();
        }
        catch (Exception error)
        {
            LogFailure("save-action", error); if (committed) Render();
            SetNotice(committed ? "Mapping saved in the workbook. Local progress could not be saved. " + error.Message :
                "Could not save the action. " + (error is IOException && !(error is InvalidDataException)
                    ? "Close the workbook in Excel and check that you can write to its folder. " : "") + error.Message, true);
        }
    }

    private void Render()
    {
        bool loaded = workbook != null;
        fileLabel.Text = loaded ? Path.GetFileName(path) : "No workbook open";
        reload.Enabled = loaded;
        view.Enabled = loaded;
        settingView = true;
        view.SelectedItem = loaded ? progress.View : "Queue";
        settingView = false;
        current = null;
        next.Visible = loaded && progress.View != "Queue";
        next.Enabled = false;
        totals.Text = "";
        if (loaded)
        {
            int mappedCount = workbook.Doors.Count(door => door.IsMapped);
            var unmapped = workbook.Doors.Where(door => door.IsUnmapped).ToList();
            int skippedCount = unmapped.Count(door => progress.Group(door) == "Skipped");
            int flaggedCount = unmapped.Count(door => progress.Group(door) == "Unlocatable");
            int needsReview = workbook.Doors.Count - mappedCount - unmapped.Count;
            totals.Text = String.Format("{0} mapped   /   {1} in queue   /   {2} skipped   /   {3} unlocatable",
                mappedCount, unmapped.Count - skippedCount - flaggedCount, skippedCount, flaggedCount);
            if (needsReview > 0) totals.Text += "   /   " + needsReview + " to check in Excel";
            int ambiguous = workbook.Doors.Count(door => door.Ambiguous && !door.IsMapped);
            if (ambiguous > 0) totals.Text += " (" + ambiguous + " share a number and location)";
            var available = DoorsIn(workbook, progress);
            current = available.FirstOrDefault(door => door.Key == progress.Selected) ?? available.FirstOrDefault();
            if (current != null) progress.Selected = current.Key;
            next.Enabled = available.Count > 1;
        }
        building.Text = current == null ? "" : current.Building.Length > 0 ? current.Building : current.Sheet;
        number.Text = current == null ? (loaded ? "No doors in this list" : "Open a workbook") : current.Number;
        floor.Text = current == null ? "-" : current.Floor.Length > 0 ? current.Floor : "Not recorded";
        location.Text = current == null ? "-" : current.Location.Length > 0 ? current.Location : "Not recorded";
        clipboard.Text = "";
        copy.Enabled = current != null;
        mapped.Enabled = current != null && !advanceTimer.Enabled;
        skip.Enabled = current != null;
        unlocatable.Enabled = current != null && progress.View != "Unlocatable";
        string existingNote;
        rowNote.Enabled = current != null;
        rowNote.Text = current != null && progress.Notes.TryGetValue(current.Key, out existingNote) ? existingNote : "";
        if (current != null && copyDuringTest) CopyNumber();
    }

    private void CopyNumber()
    {
        if (current == null) return;
        try
        {
            LocalClipboard.Copy(Handle, current.Number);
            clipboard.Text = current.RepeatedNumber ? "Number copied. Match the floor and location before mapping." :
                "Copied to clipboard. Paste with Ctrl+V.";
        }
        catch (ExternalException)
        {
            clipboard.Text = "Clipboard busy. Click Copy number to retry.";
        }
    }

    private void LogFailure(string stage, Exception error)
    {
        try
        {
            var log = Path.Combine(root, "diagnostics.log");
            Directory.CreateDirectory(root);
            var entry = DateTime.UtcNow.ToString("o") + " " + stage + " " + error.GetType().Name + Environment.NewLine;
            if (File.Exists(log) && new FileInfo(log).Length >= 65536) File.WriteAllText(log, entry);
            else File.AppendAllText(log, entry);
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    private void SetNotice(string message, bool error = false)
    {
        notice.Text = message;
        notice.ForeColor = error ? Color.FromArgb(153, 42, 29) : Muted;
    }
}

internal static class LocalClipboard
{
    private const uint UnicodeText = 13;
    private const uint MoveableMemory = 2;

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool OpenClipboard(IntPtr owner);
    [DllImport("user32.dll")]
    private static extern bool CloseClipboard();
    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool EmptyClipboard();
    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetClipboardData(uint format, IntPtr data);
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint RegisterClipboardFormat(string format);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalAlloc(uint flags, UIntPtr size);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalLock(IntPtr memory);
    [DllImport("kernel32.dll")]
    private static extern bool GlobalUnlock(IntPtr memory);
    [DllImport("kernel32.dll")]
    private static extern IntPtr GlobalFree(IntPtr memory);

    public static void Copy(IntPtr owner, string number)
    {
        uint privateFormat = RegisterClipboardFormat("ExcludeClipboardContentFromMonitorProcessing");
        if (privateFormat == 0) throw new ExternalException("Could not register the clipboard privacy format.");
        bool opened = false;
        for (int attempt = 0; attempt < 5 && !opened; attempt++)
        {
            opened = OpenClipboard(owner);
            if (!opened) Thread.Sleep(40);
        }
        if (!opened) throw new ExternalException("Could not open the clipboard.");
        try
        {
            if (!EmptyClipboard()) throw new ExternalException("Could not clear the clipboard.");
            SetData(privateFormat, new byte[] { 1 });
            SetData(UnicodeText, Encoding.Unicode.GetBytes(number + "\0"));
        }
        finally { CloseClipboard(); }
    }

    private static void SetData(uint format, byte[] data)
    {
        IntPtr memory = GlobalAlloc(MoveableMemory, (UIntPtr)data.Length);
        if (memory == IntPtr.Zero) throw new ExternalException("Could not allocate clipboard memory.");
        try
        {
            IntPtr bytes = GlobalLock(memory);
            if (bytes == IntPtr.Zero) throw new ExternalException("Could not access clipboard memory.");
            try { Marshal.Copy(data, 0, bytes, data.Length); }
            finally { GlobalUnlock(memory); }
            if (SetClipboardData(format, memory) == IntPtr.Zero)
                throw new ExternalException("Could not set clipboard data.");
            memory = IntPtr.Zero; // Windows owns the handle after SetClipboardData succeeds.
        }
        finally
        {
            if (memory != IntPtr.Zero) GlobalFree(memory);
        }
    }
}

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        bool created;
        using (var mutex = new Mutex(true, @"Local\GISMappingAssistantPortfolio-" + Workbook.HashText(Environment.UserName), out created))
        {
            if (!created)
            {
                MessageBox.Show("The assistant is already open. Switch to its existing window.", "GIS Mapping Assistant Portfolio");
                return;
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            var root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "GIS Mapping Assistant Portfolio");
            Application.Run(new Assistant(root, args.Length == 1 ? args[0] : null));
        }
    }
}
