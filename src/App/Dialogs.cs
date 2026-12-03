namespace MetaCleaner.App;

/// <summary>Небольшие диалоги с понятными кнопками вместо «Да / Нет / Отмена».</summary>
static class Dialogs
{
    static Form NewDialog(IWin32Window owner, string title, Font font, int width) => new()
    {
        Text = title, Font = font, FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent,
        MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false, AutoScaleMode = AutoScaleMode.Dpi,
        AutoScaleDimensions = new SizeF(96f, 96f), AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
        MinimumSize = new Size(width, 0), Padding = new Padding(14),
    };

    /// <summary>Сообщение с произвольными кнопками. Возвращает номер нажатой кнопки или -1 (закрыто крестиком / Esc).</summary>
    public static int Choose(IWin32Window owner, Font font, string title, string text, params string[] buttons)
    {
        using var f = NewDialog(owner, title, font, 420);
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        var label = new Label { Text = text, AutoSize = true, MaximumSize = new Size(520, 0), Margin = new Padding(0, 0, 0, 14) };
        var row = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, WrapContents = false };
        int result = -1;
        for (int i = buttons.Length - 1; i >= 0; i--)
        {
            int idx = i;
            var b = new Button { Text = buttons[i], AutoSize = true, MinimumSize = new Size(96, 30), Margin = new Padding(6, 0, 0, 0) };
            b.Click += (_, _) => { result = idx; f.Close(); };
            row.Controls.Add(b);
            if (i == 0) f.AcceptButton = b;
        }
        layout.Controls.Add(label);
        layout.Controls.Add(row);
        f.Controls.Add(layout);
        f.KeyPreview = true;
        f.KeyDown += (_, e) => { if (e.KeyCode == Keys.Escape) f.Close(); };
        f.ShowDialog(owner);
        return result;
    }

    public static string? Prompt(IWin32Window owner, Font font, string title, string label, string value)
    {
        using var f = NewDialog(owner, title, font, 380);
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        var t = new TextBox { Text = value, Width = 340, Margin = new Padding(0, 4, 0, 12) };
        var row = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill };
        var cancel = new Button { Text = "Отмена", DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(90, 30) };
        var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, AutoSize = true, MinimumSize = new Size(90, 30) };
        row.Controls.AddRange(new Control[] { cancel, ok });
        layout.Controls.Add(new Label { Text = label, AutoSize = true });
        layout.Controls.Add(t);
        layout.Controls.Add(row);
        f.Controls.Add(layout);
        f.AcceptButton = ok;
        f.CancelButton = cancel;
        return f.ShowDialog(owner) == DialogResult.OK ? t.Text : null;
    }

    /// <summary>
    /// Найденные служебные фразы чата с галочками: отмеченные будут удалены.
    /// Возвращает номера НЕотмеченных (оставить) или null — отмена.
    /// </summary>
    public static HashSet<int>? ChatPhrases(IWin32Window owner, Font font, IReadOnlyList<(string File, string Phrase)> found)
    {
        using var f = new Form
        {
            Text = "Служебные фразы чата", Font = font, StartPosition = FormStartPosition.CenterParent, MinimizeBox = false,
            ShowInTaskbar = false, AutoScaleMode = AutoScaleMode.Dpi, AutoScaleDimensions = new SizeF(96f, 96f),
            Size = new Size(900, 520), MinimumSize = new Size(520, 320),
        };
        var info = new Label
        {
            Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(10, 10, 10, 8), MaximumSize = new Size(860, 0),
            Text = "Отмеченные фразы будут удалены. Снимите галочку с того, что на самом деле нужно в тексте " +
                   "(например, задание для студентов).",
        };
        var list = new CheckedListBox { Dock = DockStyle.Fill, CheckOnClick = true, HorizontalScrollbar = true, IntegralHeight = false };
        foreach (var (file, ph) in found) list.Items.Add($"{file}:  «{ph}»", true);
        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(8), WrapContents = false,
        };
        var ok = new Button { Text = "Продолжить", DialogResult = DialogResult.OK, AutoSize = true, MinimumSize = new Size(110, 30) };
        var cancel = new Button { Text = "Отмена", DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(90, 30) };
        var none = new Button { Text = "Снять все", AutoSize = true, MinimumSize = new Size(90, 30) };
        var all = new Button { Text = "Отметить все", AutoSize = true, MinimumSize = new Size(90, 30) };
        none.Click += (_, _) => { for (int i = 0; i < list.Items.Count; i++) list.SetItemChecked(i, false); };
        all.Click += (_, _) => { for (int i = 0; i < list.Items.Count; i++) list.SetItemChecked(i, true); };
        buttons.Controls.AddRange(new Control[] { ok, cancel, none, all });
        f.Controls.Add(list);
        f.Controls.Add(info);
        f.Controls.Add(buttons);
        f.AcceptButton = ok;
        f.CancelButton = cancel;
        if (f.ShowDialog(owner) != DialogResult.OK) return null;
        var keep = new HashSet<int>();
        for (int i = 0; i < found.Count; i++) if (!list.GetItemChecked(i)) keep.Add(i);
        return keep;
    }
}
