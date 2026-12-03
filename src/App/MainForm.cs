using MetaCleaner.Core;

namespace MetaCleaner.App;

sealed class FileEntry
{
    public string Path = "";
    public string Root = "";
    public DocKind Kind;
    public DocProps Original = new();
    public DocProps Edited = new();
    public InspectResult Result = new();
    public bool Dirty => Fields.All.Any(f => Edited.Get(f.Key) != Original.Get(f.Key));
}

/// <summary>
/// Главное окно. Сверху — список файлов (несколько понятных столбцов, их можно двигать, сортировать
/// и менять ширину), снизу — карточка выбранного файла: что найдено, свойства (поле — значение),
/// журнал. Справа — настройки очистки по вкладкам, внизу панели — одна главная кнопка «Очистить».
/// Все размеры заданы для 96 dpi и масштабируются под настройки экрана Windows (125 %, 150 % …).
/// </summary>
public sealed partial class MainForm : Form
{
    static readonly Color ColEdited = Color.FromArgb(255, 241, 168);
    static readonly Color ColSuspicious = Color.FromArgb(255, 218, 218);
    static readonly Color ColHigh = Color.FromArgb(196, 43, 28), ColMed = Color.FromArgb(202, 120, 0),
        ColLow = Color.FromArgb(0, 99, 177), ColOk = Color.FromArgb(16, 124, 16);
    static readonly Color ColMuted = Color.FromArgb(110, 110, 110);
    static readonly Color ColAccent = Color.FromArgb(0, 103, 192);

    static readonly string[] BulkKeys =
    {
        Fields.Creator, Fields.LastModifiedBy, Fields.Company, Fields.Description, Fields.Title, Fields.Subject,
        Fields.Keywords, Fields.Category, Fields.ContentStatus, Fields.Manager,
    };

    readonly List<FileEntry> entries = new();
    readonly Dictionary<string, (CheckBox Chk, TextBox Box)> bulk = new();
    readonly Dictionary<string, CheckBox> optionChecks = new();
    readonly ToolTip tips = new() { AutoPopDelay = 20000, InitialDelay = 400 };
    List<Profile> profiles = ProfileStore.Load();
    readonly UiState ui = UiState.Load();
    bool filling, busy;

    // основные элементы
    readonly ToolStrip toolbar;
    readonly ToolStripButton btnSettings;
    readonly DataGridView gridFiles, gridFind, gridProps;
    readonly Label emptyHint, detailTitle;
    readonly TabControl detailTabs;
    readonly CheckBox chkShowInfo, chkRecursive;
    readonly TextBox logBox;
    readonly SplitContainer splitMain, splitFiles;
    readonly Panel settingsPanel;
    readonly ToolStripProgressBar progress;
    readonly ToolStripStatusLabel status;
    readonly Button btnClean, btnApply;

    // настройки
    CheckBox chkApp = null!, chkPlausible = null!, chkBackup = null!, chkOffice = null!;
    RadioButton rbDateKeep = null!, rbDateSet = null!, rbDateRand = null!, rbOutFolder = null!, rbInPlace = null!;
    DateTimePicker dtCreated = null!, dtModified = null!, dtFrom = null!, dtTo = null!;
    TextBox txtReviewer = null!;
    ComboBox cmbProfile = null!, cmbDash = null!;

    public MainForm()
    {
        SuspendLayout();
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoScaleDimensions = new SizeF(96f, 96f);
        Font = new Font("Segoe UI", 9f);
        Text = "MetaCleaner";
        Size = new Size(1320, 820);
        MinimumSize = new Size(900, 560);
        StartPosition = FormStartPosition.CenterScreen;
        AllowDrop = true;
        KeyPreview = true;
        DragEnter += (_, e) => { if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true) e.Effect = DragDropEffects.Copy; };
        DragDrop += (_, e) => { if (e.Data?.GetData(DataFormats.FileDrop) is string[] p) AddPaths(p); };
        KeyDown += OnKeyDown;

        // ---------- панель инструментов ----------
        toolbar = new ToolStrip
        {
            GripStyle = ToolStripGripStyle.Hidden, Padding = new Padding(8, 4, 8, 4), RenderMode = ToolStripRenderMode.System,
            ImageScalingSize = new Size(16, 16), CanOverflow = true,
        };
        toolbar.Items.Add(Btn("📂 Открыть папку", OpenFolder, "Добавить все документы Office из папки (Ctrl+O)"));
        toolbar.Items.Add(Btn("📄 Добавить файлы", AddFilesDialog, "Выбрать отдельные файлы"));
        chkRecursive = new CheckBox { Text = "с подпапками", Checked = true, AutoSize = true, BackColor = Color.Transparent };
        toolbar.Items.Add(new ToolStripControlHost(chkRecursive) { Margin = new Padding(6, 3, 6, 0) });
        toolbar.Items.Add(new ToolStripSeparator());
        toolbar.Items.Add(Btn("🔄 Перечитать", Reload, "Заново проверить файлы списка (F5)"));
        toolbar.Items.Add(Btn("✖ Убрать из списка", RemoveSelected, "Убрать выделенные файлы из списка — сами файлы не удаляются (Delete)"));
        toolbar.Items.Add(Btn("🗑 Очистить список", ClearList, "Убрать все файлы из списка"));
        btnSettings = Btn("⚙ Настройки очистки", ToggleSettings, "Показать или скрыть панель настроек справа");
        btnSettings.Alignment = ToolStripItemAlignment.Right;
        btnSettings.CheckOnClick = false;
        var export = Btn("📊 Экспорт в CSV", ExportCsv, "Сохранить список файлов со свойствами и найденными следами для Excel");
        export.Alignment = ToolStripItemAlignment.Right;
        toolbar.Items.Add(btnSettings);
        toolbar.Items.Add(export);

        // ---------- строка состояния ----------
        var statusStrip = new StatusStrip { SizingGrip = true };
        status = new ToolStripStatusLabel { Spring = true, TextAlign = ContentAlignment.MiddleLeft };
        progress = new ToolStripProgressBar { Width = 220, Visible = false };
        statusStrip.Items.Add(status);
        statusStrip.Items.Add(progress);

        // ---------- список файлов ----------
        gridFiles = NewGrid();
        gridFiles.MultiSelect = true;
        gridFiles.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        gridFiles.AllowUserToOrderColumns = true;
        gridFiles.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
        BuildFilesGrid();

        emptyHint = new Label
        {
            Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, ForeColor = ColMuted, BackColor = SystemColors.Window,
            Font = new Font("Segoe UI", 12f),
            Text = "Перетащите сюда файлы или папку\n(.docx, .pptx, .xlsx)\n\nили нажмите «Открыть папку»",
        };
        emptyHint.Click += (_, _) => OpenFolder();
        emptyHint.Cursor = Cursors.Hand;

        var filesHost = new Panel { Dock = DockStyle.Fill };
        filesHost.Controls.Add(gridFiles);
        filesHost.Controls.Add(emptyHint);

        // ---------- карточка файла ----------
        detailTitle = new Label
        {
            Dock = DockStyle.Top, Height = 30, Padding = new Padding(8, 7, 8, 0), Font = new Font("Segoe UI Semibold", 9.75f),
            AutoEllipsis = true, BackColor = SystemColors.ControlLight,
        };
        detailTabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(12, 4) };

        gridFind = NewGrid();
        gridFind.ReadOnly = true;
        gridFind.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        gridFind.AllowUserToOrderColumns = true;
        BuildFindGrid();
        chkShowInfo = new CheckBox
        {
            Text = "Показывать сведения «Инфо» (это не следы, просто для справки)", AutoSize = true, Dock = DockStyle.Top,
            Padding = new Padding(6, 4, 0, 4), Checked = ui.ShowInfo,
        };
        chkShowInfo.CheckedChanged += (_, _) => { ui.ShowInfo = chkShowInfo.Checked; FillDetails(); };
        var tabFind = new TabPage("Найдено") { Padding = new Padding(0) };
        tabFind.Controls.Add(gridFind);
        tabFind.Controls.Add(chkShowInfo);

        gridProps = NewGrid();
        gridProps.SelectionMode = DataGridViewSelectionMode.CellSelect;
        gridProps.EditMode = DataGridViewEditMode.EditOnEnter;
        BuildPropsGrid();
        var propsHint = new Label
        {
            Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(6, 5, 6, 5), ForeColor = ColMuted,
            Text = "Щёлкните по значению, чтобы изменить. Если выбрано несколько файлов, правка применится ко всем. " +
                   "Жёлтым — изменено, красным — подозрительное значение.",
            MaximumSize = new Size(900, 0),
        };
        var tabProps = new TabPage("Свойства");
        tabProps.Controls.Add(gridProps);
        tabProps.Controls.Add(propsHint);

        logBox = new TextBox
        {
            Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, WordWrap = false,
            Font = new Font("Consolas", 9f), BackColor = SystemColors.Window, BorderStyle = BorderStyle.None,
        };
        var tabLog = new TabPage("Журнал");
        tabLog.Controls.Add(logBox);
        detailTabs.TabPages.AddRange(new[] { tabFind, tabProps, tabLog });

        var detailHost = new Panel { Dock = DockStyle.Fill };
        detailHost.Controls.Add(detailTabs);
        detailHost.Controls.Add(detailTitle);

        splitFiles = new SplitContainer
        {
            Dock = DockStyle.Fill, Orientation = Orientation.Horizontal, SplitterWidth = 6, FixedPanel = FixedPanel.None,
        };
        splitFiles.Panel1.Controls.Add(filesHost);
        splitFiles.Panel2.Controls.Add(detailHost);

        // ---------- панель настроек ----------
        settingsPanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(6, 4, 6, 6) };
        btnClean = new Button
        {
            Text = "🧹  Очистить все файлы", Dock = DockStyle.Bottom, Height = 42, Font = new Font("Segoe UI Semibold", 10.5f),
            BackColor = ColAccent, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Margin = new Padding(0), Cursor = Cursors.Hand,
        };
        btnClean.FlatAppearance.BorderSize = 0;
        btnClean.Click += (_, _) => { if (!busy) CleanFiles(SelectedOrAll()); };
        btnApply = new Button
        {
            Text = "Только подставить значения (без сохранения)", Dock = DockStyle.Bottom, Height = 32, FlatStyle = FlatStyle.System,
        };
        btnApply.Click += (_, _) => { if (!busy && ApplyBulk(SelectedOrAll())) detailTabs.SelectedIndex = 1; };
        tips.SetToolTip(btnApply, "Заполнить свойства по настройкам слева, чтобы просмотреть их во вкладке «Свойства». " +
                                  "Сохранить потом — той же синей кнопкой.");
        var spacer = new Panel { Dock = DockStyle.Bottom, Height = 6 };
        settingsPanel.Controls.Add(BuildSettings());
        settingsPanel.Controls.Add(btnApply);
        settingsPanel.Controls.Add(spacer);
        settingsPanel.Controls.Add(btnClean);

        splitMain = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel2, SplitterWidth = 6 };
        splitMain.Panel1.Controls.Add(splitFiles);
        splitMain.Panel2.Controls.Add(settingsPanel);

        Controls.Add(splitMain);
        Controls.Add(toolbar);
        Controls.Add(statusStrip);
        ResumeLayout(true);

        gridFiles.SelectionChanged += (_, _) => { if (!filling) FillDetails(); };
        Load += OnLoad;
        FormClosing += OnClosing;
        RefreshAll();
    }

    // ======================= запуск и закрытие =======================

    int S(int logical) => (int)Math.Round(logical * DeviceDpi / 96f);
    int L(int device) => (int)Math.Round(device * 96f / DeviceDpi);

    void OnLoad(object? sender, EventArgs e)
    {
        if (ui.Width > 0 && ui.Height > 0)
        {
            var wa = Screen.FromControl(this).WorkingArea;
            Size = new Size(Math.Min(S(ui.Width), wa.Width), Math.Min(S(ui.Height), wa.Height));
            CenterToScreen();
        }
        if (ui.Maximized) WindowState = FormWindowState.Maximized;

        // ширины столбцов и высоты строк DataGridView сами не масштабируются — делаем это здесь
        foreach (var g in new[] { gridFiles, gridFind, gridProps })
        {
            g.RowTemplate.Height = S(26);
            g.ColumnHeadersHeight = S(28);
            foreach (DataGridViewColumn c in g.Columns)
            {
                c.MinimumWidth = S(Math.Max(40, L(c.MinimumWidth)));
                if (c.AutoSizeMode != DataGridViewAutoSizeColumnMode.Fill) c.Width = S(c.Width);
            }
        }
        foreach (DataGridViewColumn c in gridFiles.Columns)
        {
            if (ui.ColumnWidth.TryGetValue(c.Name, out var wdt) && c.AutoSizeMode != DataGridViewAutoSizeColumnMode.Fill)
                c.Width = Math.Max(c.MinimumWidth, S(wdt));
        }
        var order = gridFiles.Columns.Cast<DataGridViewColumn>()
            .OrderBy(c => ui.ColumnOrder.TryGetValue(c.Name, out var i) ? i : c.DisplayIndex).ToList();
        for (int i = 0; i < order.Count; i++) order[i].DisplayIndex = i;

        try
        {
            splitMain.Panel2MinSize = S(320);
            splitMain.SplitterDistance = Math.Max(S(420), splitMain.Width - S(400));
            splitFiles.Panel1MinSize = S(120);
            splitFiles.Panel2MinSize = S(150);
            splitFiles.SplitterDistance = ui.FilesHeight > 0 ? Math.Min(S(ui.FilesHeight), splitFiles.Height - S(160)) : (int)(splitFiles.Height * 0.45);
        }
        catch { /* слишком маленькое окно — оставляем как есть */ }
        if (!ui.SettingsVisible) ToggleSettings();

        Log("MetaCleaner запущен. " + (OfficeSession.AnyAvailable()
            ? "Microsoft Office найден — доступно пересохранение через Office."
            : "Microsoft Office не найден — пересохранение через Office недоступно."));
    }

    void OnClosing(object? sender, FormClosingEventArgs e)
    {
        if (busy) { e.Cancel = true; return; }
        if (!ConfirmDiscard()) { e.Cancel = true; return; }
        ui.Maximized = WindowState == FormWindowState.Maximized;
        var b = WindowState == FormWindowState.Normal ? Bounds : RestoreBounds;
        ui.Width = L(b.Width);
        ui.Height = L(b.Height);
        ui.FilesHeight = L(splitFiles.SplitterDistance);
        ui.SettingsVisible = !splitMain.Panel2Collapsed;
        foreach (DataGridViewColumn c in gridFiles.Columns)
        {
            ui.ColumnOrder[c.Name] = c.DisplayIndex;
            ui.ColumnWidth[c.Name] = L(c.Width);
        }
        ui.Save();
    }

    void OnKeyDown(object? sender, KeyEventArgs e)
    {
        if (busy) return;
        if (e.Control && e.KeyCode == Keys.O) { OpenFolder(); e.Handled = true; }
        else if (e.KeyCode == Keys.F5) { Reload(); e.Handled = true; }
        else if (e.KeyCode == Keys.Delete && gridFiles.Focused) { RemoveSelected(); e.Handled = true; }
        else if (e.Control && e.KeyCode == Keys.A && gridFiles.Focused) { gridFiles.SelectAll(); e.Handled = true; }
    }

    void ToggleSettings()
    {
        splitMain.Panel2Collapsed = !splitMain.Panel2Collapsed;
        btnSettings.Checked = !splitMain.Panel2Collapsed;
    }

    // ======================= построение интерфейса =======================

    ToolStripButton Btn(string text, Action a, string tip)
    {
        var b = new ToolStripButton(text) { DisplayStyle = ToolStripItemDisplayStyle.Text, Margin = new Padding(2, 1, 2, 1), ToolTipText = tip };
        b.Click += (_, _) => { if (!busy) a(); };
        return b;
    }

    static DataGridView NewGrid()
    {
        var g = new DataGridView
        {
            Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false,
            AllowUserToResizeColumns = true, RowHeadersVisible = false, BackgroundColor = SystemColors.Window,
            BorderStyle = BorderStyle.None, CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single, EnableHeadersVisualStyles = false,
            ShowCellToolTips = true, GridColor = Color.FromArgb(230, 230, 230), StandardTab = true,
        };
        g.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(243, 243, 243);
        g.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9f);
        g.ColumnHeadersDefaultCellStyle.Padding = new Padding(4, 0, 4, 0);
        g.ColumnHeadersDefaultCellStyle.SelectionBackColor = g.ColumnHeadersDefaultCellStyle.BackColor;
        g.DefaultCellStyle.Padding = new Padding(4, 0, 4, 0);
        g.DefaultCellStyle.SelectionBackColor = Color.FromArgb(204, 228, 247);
        g.DefaultCellStyle.SelectionForeColor = Color.Black;
        g.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(250, 250, 250);
        typeof(DataGridView).GetProperty("DoubleBuffered",
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)?.SetValue(g, true);
        return g;
    }

    static DataGridViewTextBoxColumn Col(DataGridView g, string name, string header, int width, float fill = 0)
    {
        var c = new DataGridViewTextBoxColumn
        {
            Name = name, HeaderText = header, Width = width, MinimumWidth = Math.Min(width, 50),
            SortMode = DataGridViewColumnSortMode.Automatic, ReadOnly = true,
        };
        if (fill > 0) { c.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill; c.FillWeight = fill; }
        g.Columns.Add(c);
        return c;
    }

    void BuildFilesGrid()
    {
        Col(gridFiles, "file", "Файл", 260, fill: 45);
        Col(gridFiles, "score", "Следы", 110);
        Col(gridFiles, "count", "Найдено", 80).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
        Col(gridFiles, "kind", "Тип", 90);
        Col(gridFiles, "state", "Правки", 100);
        Col(gridFiles, "author", "Автор", 150);
        Col(gridFiles, "modified", "Изменён", 125);
        Col(gridFiles, "folder", "Папка", 220, fill: 30);
        gridFiles.Columns["count"]!.ValueType = typeof(int);

        gridFiles.CellFormatting += (_, e) =>
        {
            if (e.RowIndex < 0 || e.CellStyle == null || gridFiles.Rows[e.RowIndex].Tag is not FileEntry en) return;
            switch (gridFiles.Columns[e.ColumnIndex].Name)
            {
                case "score":
                    e.CellStyle.ForeColor = en.Result.Error != null ? ColHigh : SevColor(en.Result.Score);
                    e.CellStyle.Font = new Font(Font, FontStyle.Bold);
                    break;
                case "state":
                    if (en.Dirty) e.CellStyle.BackColor = ColEdited;
                    break;
                case "folder":
                    e.CellStyle.ForeColor = ColMuted;
                    break;
            }
        };
        gridFiles.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0) detailTabs.SelectedIndex = 0; };

        var menu = new ContextMenuStrip();
        menu.Items.Add("🧹 Очистить выбранные", null, (_, _) => CleanFiles(SelectedEntries()));
        menu.Items.Add("Подставить значения из настроек", null, (_, _) => { if (ApplyBulk(SelectedEntries())) detailTabs.SelectedIndex = 1; });
        menu.Items.Add("Отменить правки", null, (_, _) => ResetEdits(SelectedEntries()));
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("Открыть файл", null, (_, _) => { foreach (var en in SelectedEntries().Take(5)) Shell(en.Path); });
        menu.Items.Add("Показать в папке", null, (_, _) =>
        {
            var en = SelectedEntries().FirstOrDefault();
            if (en != null) Shell("explorer.exe", $"/select,\"{en.Path}\"");
        });
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("Убрать из списка", null, (_, _) => RemoveSelected());
        menu.Opening += (_, e) => e.Cancel = busy || gridFiles.SelectedRows.Count == 0;
        gridFiles.ContextMenuStrip = menu;
        gridFiles.CellMouseDown += (_, e) =>
        {
            // правая кнопка по невыделенной строке — выделить её
            if (e.Button != MouseButtons.Right || e.RowIndex < 0 || gridFiles.Rows[e.RowIndex].Selected) return;
            gridFiles.ClearSelection();
            gridFiles.Rows[e.RowIndex].Selected = true;
        };
    }

    void BuildFindGrid()
    {
        Col(gridFind, "sev", "Уровень", 95);
        Col(gridFind, "cat", "Категория", 110);
        Col(gridFind, "msg", "Что найдено", 400, fill: 70);
        Col(gridFind, "fix", "Как исправить", 170);
        Col(gridFind, "file", "Файл", 180, fill: 20);
        gridFind.DefaultCellStyle.WrapMode = DataGridViewTriState.False;
        gridFind.CellFormatting += (_, e) =>
        {
            if (e.RowIndex < 0 || e.CellStyle == null || gridFind.Rows[e.RowIndex].Tag is not Finding f) return;
            if (gridFind.Columns[e.ColumnIndex].Name == "sev")
            {
                e.CellStyle.ForeColor = SevColor(f.Severity);
                e.CellStyle.Font = new Font(Font, FontStyle.Bold);
            }
            else if (gridFind.Columns[e.ColumnIndex].Name is "fix" or "file") e.CellStyle.ForeColor = ColMuted;
        };
    }

    void BuildPropsGrid()
    {
        Col(gridProps, "field", "Поле", 170);
        var v = Col(gridProps, "value", "Значение", 300, fill: 100);
        v.ReadOnly = false;
        v.SortMode = DataGridViewColumnSortMode.NotSortable;
        gridProps.Columns["field"]!.SortMode = DataGridViewColumnSortMode.NotSortable;
        gridProps.Columns["field"]!.DefaultCellStyle.ForeColor = ColMuted;

        gridProps.CellFormatting += (_, e) =>
        {
            if (e.RowIndex < 0 || e.CellStyle == null || gridProps.Columns[e.ColumnIndex].Name != "value") return;
            if (gridProps.Rows[e.RowIndex].Tag is not string key) return;
            var sel = SelectedEntries();
            if (sel.Count == 0) return;
            if (sel.Any(en => en.Edited.Get(key) != en.Original.Get(key))) e.CellStyle.BackColor = ColEdited;
            else if (sel.Any(en => en.Result.SuspiciousFields.Contains(key))) e.CellStyle.BackColor = ColSuspicious;
            if (Mixed(sel, key) && !gridProps.Rows[e.RowIndex].Cells[e.ColumnIndex].IsInEditMode)
            {
                e.Value = "(разные значения)";
                e.CellStyle.ForeColor = ColMuted;
                e.CellStyle.Font = new Font(Font, FontStyle.Italic);
                e.FormattingApplied = true;
            }
        };
        gridProps.CellValueChanged += (_, e) =>
        {
            if (filling || e.RowIndex < 0 || gridProps.Rows[e.RowIndex].Tag is not string key) return;
            var value = gridProps.Rows[e.RowIndex].Cells["value"].Value?.ToString()?.Trim() ?? "";
            foreach (var en in SelectedEntries().Where(x => x.Result.Error == null)) en.Edited[key] = value;
            gridProps.InvalidateRow(e.RowIndex);
            RefreshFileRows();
            UpdateStatus();
        };
        gridProps.KeyDown += (_, e) =>
        {
            // Delete — очистить значение у выбранных файлов
            if (e.KeyCode != Keys.Delete || gridProps.IsCurrentCellInEditMode) return;
            foreach (DataGridViewCell c in gridProps.SelectedCells)
                if (!c.ReadOnly) c.Value = "";
            e.Handled = true;
        };
    }

    static bool Mixed(List<FileEntry> sel, string key) => sel.Select(en => en.Edited.Get(key)).Distinct().Count() > 1;

    // ---------- панель настроек ----------

    CheckBox Opt(string key, string text, bool on, string? tip = null)
    {
        var c = new CheckBox { Text = text, Checked = on, AutoSize = true, Margin = new Padding(3, 4, 3, 2) };
        if (tip != null) tips.SetToolTip(c, tip);
        optionChecks[key] = c;
        return c;
    }

    static DateTimePicker Dtp(DateTime value) => new()
    {
        Format = DateTimePickerFormat.Custom, CustomFormat = "dd.MM.yyyy HH:mm", Width = 150, Value = value,
    };

    /// <summary>Вертикальный столбец элементов во вкладке с прокруткой.</summary>
    static (TabPage Page, TableLayoutPanel Body) SettingsPage(string title)
    {
        var page = new TabPage(title) { AutoScroll = true, Padding = new Padding(6), UseVisualStyleBackColor = true };
        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1,
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        page.Controls.Add(body);
        return (page, body);
    }

    static Label Caption(string text) => new()
    {
        Text = text, AutoSize = true, Font = new Font("Segoe UI Semibold", 9f), Margin = new Padding(3, 10, 3, 2),
    };

    static Label Note(string text) => new()
    {
        Text = text, AutoSize = true, ForeColor = ColMuted, Margin = new Padding(3, 2, 3, 4), MaximumSize = new Size(330, 0),
    };

    Control BuildSettings()
    {
        var host = new Panel { Dock = DockStyle.Fill };

        // --- профиль ---
        var prof = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, Padding = new Padding(0, 0, 0, 6) };
        prof.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        prof.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        prof.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        cmbProfile = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(3, 4, 3, 3) };
        cmbProfile.SelectedIndexChanged += (_, _) => { if (cmbProfile.SelectedIndex > 0) ApplyProfile(profiles[cmbProfile.SelectedIndex - 1]); };
        var bSave = new Button { Text = "Сохранить", AutoSize = true, FlatStyle = FlatStyle.System };
        bSave.Click += (_, _) => SaveProfile();
        var bDel = new Button { Text = "Удалить", AutoSize = true, FlatStyle = FlatStyle.System };
        bDel.Click += (_, _) => DeleteProfile();
        tips.SetToolTip(cmbProfile, "Профиль — сохранённый набор всех настроек справа, например «Лекции».");
        prof.Controls.Add(new Label { Text = "Профиль:", AutoSize = true, Margin = new Padding(3, 8, 3, 0) }, 0, 0);
        prof.SetColumnSpan(prof.GetControlFromPosition(0, 0)!, 3);
        prof.Controls.Add(cmbProfile, 0, 1);
        prof.Controls.Add(bSave, 1, 1);
        prof.Controls.Add(bDel, 2, 1);
        FillProfiles();

        var tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(10, 4) };
        tabs.TabPages.Add(BuildAuthorPage());
        tabs.TabPages.Add(BuildTextPage());
        tabs.TabPages.Add(BuildSavePage());

        host.Controls.Add(tabs);
        host.Controls.Add(prof);
        return host;
    }

    TabPage BuildAuthorPage()
    {
        var (page, body) = SettingsPage("Автор и даты");
        body.Controls.Add(Note("Отмеченные поля будут заменены во всех очищаемых файлах. Пустое отмеченное поле — очистить."));

        var fields = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Margin = new Padding(0) };
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        int row = 0;
        foreach (var k in BulkKeys)
        {
            var c = new CheckBox { Text = Fields.Label(k), AutoSize = true, Margin = new Padding(3, 6, 6, 0) };
            var b = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(3, 3, 3, 3) };
            if (k == Fields.LastModifiedBy) b.PlaceholderText = "пусто = как автор";
            if (k == Fields.Description) b.PlaceholderText = "пусто = убрать комментарий";
            b.TextChanged += (_, _) => { if (b.Focused) c.Checked = true; };
            bulk[k] = (c, b);
            fields.Controls.Add(c, 0, row);
            fields.Controls.Add(b, 1, row);
            row++;
        }
        bulk[Fields.Creator].Chk.Checked = true;
        bulk[Fields.LastModifiedBy].Chk.Checked = true;
        bulk[Fields.Description].Chk.Checked = true;
        body.Controls.Add(fields);

        body.Controls.Add(Caption("Как будто документ сделан в Office"));
        chkApp = Opt("app", "Приложение — Microsoft Office", true,
            "Word → «Microsoft Office Word», PowerPoint → «Microsoft Office PowerPoint», Excel → «Microsoft Excel», версия 16.0000");
        chkPlausible = Opt("plausible", "Правдоподобные редакция и время правки", true,
            "Редакция 3–25, время правки 25–240 минут (но не больше промежутка между датами)");
        body.Controls.Add(chkApp);
        body.Controls.Add(chkPlausible);

        body.Controls.Add(Caption("Даты создания и изменения"));
        rbDateKeep = new RadioButton { Text = "не менять", Checked = true, AutoSize = true };
        rbDateSet = new RadioButton { Text = "задать:", AutoSize = true };
        rbDateRand = new RadioButton { Text = "случайно в промежутке:", AutoSize = true };
        dtCreated = Dtp(DateTime.Now.AddDays(-3).Date.AddHours(10));
        dtModified = Dtp(DateTime.Now.AddDays(-1).Date.AddHours(17).AddMinutes(40));
        dtFrom = Dtp(DateTime.Now.AddDays(-14).Date.AddHours(9));
        dtTo = Dtp(DateTime.Now.Date.AddHours(-2));
        var dates = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Dock = DockStyle.Top, Margin = new Padding(0) };
        dates.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        dates.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        void Span(Control c) { dates.Controls.Add(c); dates.SetColumnSpan(c, 2); }
        void Pair(string label, Control c)
        {
            dates.Controls.Add(new Label { Text = label, AutoSize = true, Margin = new Padding(24, 7, 3, 0) });
            dates.Controls.Add(c);
        }
        Span(rbDateKeep);
        Span(rbDateSet);
        Pair("создан", dtCreated);
        Pair("изменён", dtModified);
        Span(rbDateRand);
        Pair("с", dtFrom);
        Pair("по", dtTo);
        body.Controls.Add(dates);
        dtCreated.ValueChanged += (_, _) => rbDateSet.Checked = true;
        dtModified.ValueChanged += (_, _) => rbDateSet.Checked = true;
        dtFrom.ValueChanged += (_, _) => rbDateRand.Checked = true;
        dtTo.ValueChanged += (_, _) => rbDateRand.Checked = true;
        return page;
    }

    TabPage BuildTextPage()
    {
        var (page, body) = SettingsPage("Текст");
        var dashRow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0), Dock = DockStyle.Top };
        var chkDash = Opt("textDash", "Длинные тире «—» заменить на", true,
            "Word при наборе « - » сам ставит короткое тире «–». Длинное «—» почти всегда вставлено генератором или скопировано. " +
            "Текст, набранный моноширинным шрифтом (код), не меняется.");
        cmbDash = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 100, Margin = new Padding(3, 2, 3, 0) };
        cmbDash.Items.AddRange(new object[] { "«–» тире", "«-» дефис" });
        cmbDash.SelectedIndex = 0;
        dashRow.Controls.AddRange(new Control[] { chkDash, cmbDash });
        body.Controls.Add(dashRow);
        var rename = Opt("textRename", "…и в именах файлов", true);
        rename.Margin = new Padding(22, 2, 3, 2);
        body.Controls.Add(rename);
        body.Controls.Add(Opt("textMd", "Markdown → оформление", true,
            "**текст** становится полужирным, `код` — моноширинным, # Заголовок — заголовком, [текст](адрес) — ссылкой, " +
            "строки «| a | b |» — таблицей Word. Разделители ``` и --- удаляются. Код (моноширинный шрифт) не меняется."));
        body.Controls.Add(Opt("textChat", "Удалить фразы чат-бота (с подтверждением)", true,
            "«Конечно! Вот обновлённый вариант…», «Надеюсь, это поможет», «Если хотите, я могу…». " +
            "Перед сохранением программа покажет список: снимите галочки с того, что нужно оставить."));
        body.Controls.Add(Opt("textPh", "Заполнить [Ваше имя], [Дата] из свойств", true,
            "Имя — из поля «Автор», организация — из «Организация», дата — из «Изменён». Незаполненные шаблоны перечисляются в журнале."));
        body.Controls.Add(Opt("altText", "Убрать пути и подозрительные подписи картинок", true,
            "Например «/home/claude/assets/logo.png» — python-pptx записывает путь к картинке в её описание."));
        body.Controls.Add(Note("Упоминания ИИ в тексте и эмодзи программа только показывает — их правите вы."));
        return page;
    }

    TabPage BuildSavePage()
    {
        var (page, body) = SettingsPage("Сохранение");
        body.Controls.Add(Caption("Куда сохранять"));
        rbOutFolder = new RadioButton { Text = "Копии в подпапку «cleaned» (исходники не меняются)", Checked = true, AutoSize = true };
        rbInPlace = new RadioButton { Text = "Перезаписать исходные файлы", AutoSize = true };
        chkBackup = Opt("backup", "с резервной копией", true,
            "Копии кладутся не рядом с документами, а в " + SaveOptions.DefaultBackupFolder +
            " — чтобы файл со старыми метаданными случайно не ушёл вместе с папкой.");
        chkBackup.Margin = new Padding(22, 2, 3, 2);
        rbInPlace.CheckedChanged += (_, _) => chkBackup.Enabled = rbInPlace.Checked;
        chkBackup.Enabled = false;
        body.Controls.Add(rbOutFolder);
        body.Controls.Add(rbInPlace);
        body.Controls.Add(chkBackup);

        body.Controls.Add(Caption("Что ещё убрать"));
        body.Controls.Add(Opt("custom", "Пользовательские свойства", true, "docProps/custom.xml — туда генераторы и плагины пишут свои метки"));
        var revRow = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Dock = DockStyle.Top, Margin = new Padding(0) };
        revRow.Controls.Add(Opt("reviewers", "Авторов примечаний заменить на:", true));
        txtReviewer = new TextBox { PlaceholderText = "пусто = автор документа", Dock = DockStyle.Fill, Margin = new Padding(22, 0, 3, 4) };
        revRow.Controls.Add(txtReviewer);
        body.Controls.Add(revRow);
        body.Controls.Add(Opt("images", "Метаданные картинок (EXIF, C2PA)", true,
            "EXIF/XMP, текстовые блоки PNG (например, Software: matplotlib) и подписи C2PA от ИИ-генераторов. Сама картинка не меняется."));
        body.Controls.Add(Opt("embedded", "Свойства встроенных диаграмм", true));
        body.Controls.Add(Opt("utm", "Метки utm_source=chatgpt.com в ссылках", true));
        body.Controls.Add(Opt("traces", "Путь к шаблону Word и имя принтера", true,
            "Word хранит путь к шаблону (часто C:\\Users\\Имя\\…), а все программы Office — настройки печати с именем принтера."));
        body.Controls.Add(Opt("zone", "Отметку «Загружено из интернета»", true,
            "Скрытый поток Zone.Identifier: Windows хранит в нём адрес, откуда скачан файл"));

        body.Controls.Add(Caption("Как у Office"));
        body.Controls.Add(Opt("zip", "Даты внутри архива 1980-01-01", true,
            "Microsoft Office записывает в архив нулевые даты, а библиотеки-генераторы — реальное время сборки"));
        body.Controls.Add(Opt("filetimes", "Даты файла в Windows = даты документа", true));
        bool officeOk = OfficeSession.AnyAvailable();
        chkOffice = Opt("office", "Пересохранить через Microsoft Office" + (officeOk ? "" : " (не найден)"), false,
            "Каждый файл открывается в Word/PowerPoint/Excel в фоне и сохраняется. Office сам перестраивает структуру файла. " +
            "Медленнее. Перед запуском закройте эти файлы в Office.");
        chkOffice.Enabled = officeOk;
        body.Controls.Add(chkOffice);
        return page;
    }

    static Color SevColor(Severity s) => s switch
    {
        Severity.High => ColHigh, Severity.Medium => ColMed, Severity.Low => ColLow, _ => ColOk,
    };

    static string ScoreText(InspectResult r) => r.Error != null ? "● Ошибка" : r.Score switch
    {
        Severity.High => "● Высокий",
        Severity.Medium => "● Средний",
        Severity.Low => "● Низкий",
        _ => "✓ Чисто",
    };
}
