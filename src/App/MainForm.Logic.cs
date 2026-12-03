using System.Diagnostics;
using System.Text;
using MetaCleaner.Core;

namespace MetaCleaner.App;

public sealed partial class MainForm
{
    // ======================= загрузка файлов =======================

    void OpenFolder()
    {
        using var d = new FolderBrowserDialog { Description = "Папка с документами", UseDescriptionForTitle = true };
        if (d.ShowDialog(this) == DialogResult.OK) AddPaths(new[] { d.SelectedPath });
    }

    void AddFilesDialog()
    {
        using var d = new OpenFileDialog
        {
            Multiselect = true, Title = "Документы Office",
            Filter = "Документы Office|*.docx;*.docm;*.pptx;*.pptm;*.xlsx;*.xlsm|Все файлы|*.*",
        };
        if (d.ShowDialog(this) == DialogResult.OK) AddPaths(d.FileNames);
    }

    public async void AddPaths(IEnumerable<string> paths)
    {
        if (busy) return;
        var list = new List<(string File, string Root)>();
        foreach (var p in paths)
        {
            if (Directory.Exists(p))
                list.AddRange(Scanner.FindFiles(p, chkRecursive.Checked).Select(f => (f, p)));
            else if (File.Exists(p) && Fields.KindFromPath(p) != null)
                list.Add((p, Path.GetDirectoryName(Path.GetFullPath(p))!));
        }
        var known = entries.Select(e => e.Path).ToHashSet(StringComparer.OrdinalIgnoreCase);
        list = list.Where(x => known.Add(Path.GetFullPath(x.File))).ToList();
        if (list.Count == 0) { status.Text = "Новых документов Office не найдено."; return; }

        var loaded = await RunBusy(list.Count, "Проверка", report =>
            list.Select((x, i) => { var en = LoadEntry(x.File, x.Root); report(i + 1); return en; }).ToList());
        entries.AddRange(loaded);
        RefreshAll();
        Log($"Добавлено файлов: {loaded.Count}. С высоким уровнем следов: {loaded.Count(e => e.Result.Score == Severity.High)}.");
    }

    static FileEntry LoadEntry(string path, string root)
    {
        var full = Path.GetFullPath(path);
        var r = Inspector.InspectFile(full);
        return new FileEntry { Path = full, Root = root, Kind = r.Kind, Result = r, Original = r.Props.Clone(), Edited = r.Props.Clone() };
    }

    async void Reload()
    {
        if (entries.Count == 0 || !ConfirmDiscard()) return;
        var list = entries.Where(e => File.Exists(e.Path)).Select(e => (e.Path, e.Root)).ToList();
        var loaded = await RunBusy(list.Count, "Проверка", report =>
            list.Select((x, i) => { var en = LoadEntry(x.Path, x.Root); report(i + 1); return en; }).ToList());
        entries.Clear();
        entries.AddRange(loaded);
        RefreshAll();
    }

    void RemoveSelected()
    {
        var sel = SelectedEntries();
        if (sel.Count == 0) return;
        if (sel.Any(e => e.Dirty) && Dialogs.Choose(this, Font, "MetaCleaner",
                "У части выбранных файлов есть несохранённые правки. Убрать их из списка?", "Убрать", "Отмена") != 0) return;
        foreach (var en in sel) entries.Remove(en);
        RefreshAll();
    }

    void ClearList()
    {
        if (entries.Count == 0 || !ConfirmDiscard()) return;
        entries.Clear();
        RefreshAll();
    }

    bool ConfirmDiscard()
    {
        int dirty = entries.Count(e => e.Dirty);
        if (dirty == 0) return true;
        return Dialogs.Choose(this, Font, "MetaCleaner",
            $"Есть несохранённые правки в {dirty} файл(ах). Отменить их?", "Отменить правки", "Вернуться") == 0;
    }

    // ======================= таблицы =======================

    void RefreshAll()
    {
        FillFiles();
        FillDetails();
        UpdateStatus();
    }

    void FillFiles()
    {
        filling = true;
        var selected = SelectedEntries().ToHashSet();
        gridFiles.SuspendLayout();
        gridFiles.Rows.Clear();
        foreach (var en in entries)
        {
            int i = gridFiles.Rows.Add();
            var r = gridFiles.Rows[i];
            r.Tag = en;
            SetFileRow(r, en);
            r.Selected = selected.Contains(en);
        }
        if (gridFiles.SelectedRows.Count == 0 && gridFiles.Rows.Count > 0) gridFiles.Rows[0].Selected = true;
        gridFiles.ResumeLayout();
        filling = false;
        emptyHint.Visible = entries.Count == 0;
        gridFiles.Visible = entries.Count > 0;
    }

    void SetFileRow(DataGridViewRow r, FileEntry en)
    {
        r.Cells["file"].Value = Path.GetFileName(en.Path);
        r.Cells["file"].ToolTipText = en.Path;
        r.Cells["kind"].Value = Fields.KindName(en.Kind);
        r.Cells["score"].Value = ScoreText(en.Result);
        int n = en.Result.Findings.Count(f => f.Severity >= Severity.Low);
        r.Cells["count"].Value = n;
        r.Cells["count"].ToolTipText = string.Join("\n", en.Result.Findings
            .Where(f => f.Severity >= Severity.Medium).Take(12).Select(f => "• " + f.Message));
        r.Cells["state"].Value = en.Dirty ? "изменено" : "";
        r.Cells["author"].Value = en.Edited.Get(Fields.Creator);
        r.Cells["modified"].Value = en.Edited.Get(Fields.Modified);
        r.Cells["folder"].Value = Path.GetDirectoryName(en.Path);
    }

    void RefreshFileRows()
    {
        foreach (DataGridViewRow r in gridFiles.Rows)
            if (r.Tag is FileEntry en) SetFileRow(r, en);
        gridFiles.Invalidate();
    }

    /// <summary>Карточка выбранных файлов: что найдено и свойства.</summary>
    void FillDetails()
    {
        var sel = SelectedEntries();
        UpdateCleanButton(sel);

        detailTitle.Text = sel.Count switch
        {
            0 => entries.Count == 0 ? "Файлы не выбраны" : "Выберите файл в списке",
            1 => $"{Path.GetFileName(sel[0].Path)}  —  {ScoreText(sel[0].Result).TrimStart('●', '✓', ' ')}",
            _ => $"Выбрано файлов: {sel.Count}",
        };

        // найдено
        gridFind.SuspendLayout();
        gridFind.Rows.Clear();
        gridFind.Columns["file"]!.Visible = sel.Count > 1;
        int shown = 0;
        foreach (var en in sel)
            foreach (var f in en.Result.Findings.Where(f => chkShowInfo.Checked || f.Severity > Severity.Info)
                         .OrderByDescending(f => f.Severity))
            {
                int i = gridFind.Rows.Add(Finding.SeverityName(f.Severity), f.Category, f.Message, f.Fix, Path.GetFileName(en.Path));
                var r = gridFind.Rows[i];
                r.Tag = f;
                r.Cells["msg"].ToolTipText = f.Message;
                shown++;
            }
        gridFind.ResumeLayout();
        int hidden = sel.Sum(en => en.Result.Findings.Count(f => f.Severity == Severity.Info));
        detailTabs.TabPages[0].Text = shown > 0 ? $"Найдено ({shown})" : "Найдено";
        chkShowInfo.Text = $"Показывать сведения «Инфо» — это не следы, просто для справки ({hidden})";

        // свойства
        filling = true;
        gridProps.Rows.Clear();
        if (sel.Count > 0)
        {
            foreach (var (k, label) in Fields.All)
            {
                var values = sel.Select(en => en.Edited.Get(k)).Distinct().ToList();
                int i = gridProps.Rows.Add(label, values.Count == 1 ? values[0] : "");
                var r = gridProps.Rows[i];
                r.Tag = k;
                r.Cells["value"].ReadOnly = sel.All(en => en.Result.Error != null);
                if (sel.Count == 1 && sel[0].Original.Get(k) != sel[0].Edited.Get(k))
                    r.Cells["value"].ToolTipText = "Было: " + sel[0].Original.Get(k);
            }
            if (sel.Count == 1 && sel[0].Original.Custom.Count > 0)
            {
                var custom = sel[0].Original.Custom;
                int i = gridProps.Rows.Add("Польз. свойства", string.Join(", ", custom.Select(c => c.Name)));
                gridProps.Rows[i].ReadOnly = true;
                gridProps.Rows[i].Cells["value"].ToolTipText = string.Join("\n", custom.Select(c => $"{c.Name} = {c.Value}"));
            }
        }
        filling = false;
    }

    void UpdateCleanButton(List<FileEntry>? sel = null)
    {
        sel ??= SelectedEntries();
        btnClean.Text = sel.Count > 1 ? $"🧹  Очистить выбранные ({sel.Count})"
            : entries.Count > 0 ? $"🧹  Очистить все файлы ({entries.Count})" : "🧹  Очистить файлы…";
        btnApply.Text = sel.Count > 1 ? "Только подставить значения в выбранные" : "Только подставить значения (без сохранения)";
    }

    void UpdateStatus()
    {
        if (busy) return;
        int hi = entries.Count(e => e.Result.Score == Severity.High);
        int me = entries.Count(e => e.Result.Score == Severity.Medium);
        int dirty = entries.Count(e => e.Dirty);
        status.Text = entries.Count == 0
            ? "Перетащите файлы .docx / .pptx / .xlsx в окно или нажмите «Открыть папку»"
            : $"Файлов: {entries.Count}   •   высокий уровень следов: {hi}   •   средний: {me}" +
              (dirty > 0 ? $"   •   с несохранёнными правками: {dirty}" : "");
    }

    List<FileEntry> SelectedEntries() =>
        gridFiles.SelectedRows.Cast<DataGridViewRow>().OrderBy(r => r.Index)
            .Select(r => r.Tag).OfType<FileEntry>().ToList();

    /// <summary>Несколько выделенных строк — они; одна или ни одной — все файлы списка.</summary>
    List<FileEntry> SelectedOrAll()
    {
        var sel = SelectedEntries();
        return sel.Count > 1 ? sel : entries.ToList();
    }

    // ======================= подстановка значений =======================

    bool ApplyBulk(List<FileEntry> targets)
    {
        gridProps.EndEdit();
        targets = targets.Where(e => e.Result.Error == null).ToList();
        if (targets.Count == 0)
        {
            if (entries.Count == 0) OpenFolder();
            return false;
        }
        if (rbDateSet.Checked && dtCreated.Value > dtModified.Value)
        {
            Dialogs.Choose(this, Font, "MetaCleaner", "Дата создания позже даты изменения.", "OK");
            return false;
        }
        if (rbDateRand.Checked && dtTo.Value <= dtFrom.Value.AddHours(2))
        {
            Dialogs.Choose(this, Font, "MetaCleaner", "Промежуток для случайных дат должен быть больше двух часов.", "OK");
            return false;
        }

        var rnd = new Random();
        foreach (var en in targets)
        {
            foreach (var k in BulkKeys)
            {
                var (chk, box) = bulk[k];
                if (!chk.Checked) continue;
                var v = box.Text.Trim();
                if (k == Fields.LastModifiedBy && v == "")
                    v = bulk[Fields.Creator].Chk.Checked ? bulk[Fields.Creator].Box.Text.Trim() : en.Edited.Get(Fields.Creator);
                en.Edited[k] = v;
            }

            if (chkApp.Checked)
            {
                en.Edited[Fields.Application] = Fields.ExpectedApplication(en.Kind);
                en.Edited[Fields.AppVersion] = "16.0000";
                if (en.Kind == DocKind.Word && en.Edited.Get(Fields.Template).Trim() == "")
                    en.Edited[Fields.Template] = "Normal.dotm";
            }

            if (rbDateSet.Checked)
            {
                en.Edited[Fields.Created] = dtCreated.Value.ToString(Fields.DateFormat);
                en.Edited[Fields.Modified] = dtModified.Value.ToString(Fields.DateFormat);
            }
            else if (rbDateRand.Checked)
            {
                var from = dtFrom.Value; var to = dtTo.Value;
                double span = (to - from).TotalMinutes;
                var c = from.AddMinutes(rnd.NextDouble() * (span - 120));
                var m = c.AddMinutes(60 + rnd.NextDouble() * ((to - c).TotalMinutes - 60));
                en.Edited[Fields.Created] = c.ToString(Fields.DateFormat);
                en.Edited[Fields.Modified] = m.ToString(Fields.DateFormat);
            }

            if (chkPlausible.Checked && en.Kind != DocKind.Excel)
            {
                en.Edited[Fields.Revision] = rnd.Next(3, 26).ToString();
                int minutes = rnd.Next(25, 241);
                if (Fields.TryParseLocal(en.Edited.Get(Fields.Created), out var c) &&
                    Fields.TryParseLocal(en.Edited.Get(Fields.Modified), out var m))
                {
                    int gap = (int)Math.Max(5, (m - c).TotalMinutes);
                    if (minutes > gap) minutes = rnd.Next(Math.Max(1, gap / 3), gap + 1);
                }
                en.Edited[Fields.TotalTime] = minutes.ToString();
            }
        }
        RefreshFileRows();
        FillDetails();
        UpdateStatus();
        status.Text = $"Значения подставлены в {targets.Count} файл(ов). Проверьте вкладку «Свойства» и нажмите синюю кнопку.";
        return true;
    }

    void ResetEdits(List<FileEntry> targets)
    {
        foreach (var en in targets) en.Edited = en.Original.Clone();
        RefreshFileRows();
        FillDetails();
        UpdateStatus();
    }

    // ======================= профили =======================

    void FillProfiles(string? select = null)
    {
        cmbProfile.Items.Clear();
        cmbProfile.Items.Add("— настройки по умолчанию —");
        foreach (var p in profiles) cmbProfile.Items.Add(p.Name);
        int idx = select == null ? 0 : profiles.FindIndex(p => p.Name == select) + 1;
        cmbProfile.SelectedIndex = Math.Max(0, idx);
    }

    void SaveProfile()
    {
        var current = cmbProfile.SelectedIndex > 0 ? profiles[cmbProfile.SelectedIndex - 1].Name : "Лекции";
        var name = Dialogs.Prompt(this, Font, "Сохранить профиль", "Название профиля:", current);
        if (string.IsNullOrWhiteSpace(name)) return;
        var p = new Profile { Name = name.Trim() };
        foreach (var (k, (chk, box)) in bulk)
        {
            p.Checks["field:" + k] = chk.Checked;
            p.Values[k] = box.Text;
        }
        foreach (var (k, c) in optionChecks) p.Checks[k] = c.Checked;
        p.Values["reviewer"] = txtReviewer.Text;
        p.Values["dash"] = cmbDash.SelectedIndex.ToString();
        p.Values["dates"] = rbDateSet.Checked ? "set" : rbDateRand.Checked ? "random" : "keep";
        p.Checks["inPlace"] = rbInPlace.Checked;
        profiles.RemoveAll(x => x.Name == p.Name);
        profiles.Add(p);
        ProfileStore.Save(profiles);
        FillProfiles(p.Name);
        Log($"Профиль «{p.Name}» сохранён.");
    }

    void DeleteProfile()
    {
        if (cmbProfile.SelectedIndex <= 0) return;
        var p = profiles[cmbProfile.SelectedIndex - 1];
        if (Dialogs.Choose(this, Font, "MetaCleaner", $"Удалить профиль «{p.Name}»?", "Удалить", "Отмена") != 0) return;
        profiles.Remove(p);
        ProfileStore.Save(profiles);
        FillProfiles();
    }

    void ApplyProfile(Profile p)
    {
        foreach (var (k, (chk, box)) in bulk)
        {
            if (p.Checks.TryGetValue("field:" + k, out var on)) chk.Checked = on;
            if (p.Values.TryGetValue(k, out var v)) box.Text = v;
        }
        foreach (var (k, c) in optionChecks)
            if (p.Checks.TryGetValue(k, out var on) && c.Enabled) c.Checked = on;
        if (p.Values.TryGetValue("reviewer", out var r)) txtReviewer.Text = r;
        if (p.Values.TryGetValue("dash", out var ds) && int.TryParse(ds, out var di) && di is 0 or 1) cmbDash.SelectedIndex = di;
        if (p.Values.TryGetValue("dates", out var dt))
        {
            rbDateSet.Checked = dt == "set";
            rbDateRand.Checked = dt == "random";
            rbDateKeep.Checked = dt == "keep";
        }
        if (p.Checks.TryGetValue("inPlace", out var ip)) { rbInPlace.Checked = ip; rbOutFolder.Checked = !ip; }
        status.Text = $"Загружен профиль «{p.Name}».";
    }

    // ======================= сохранение =======================

    SaveOptions CollectOptions() => new()
    {
        InPlace = rbInPlace.Checked,
        MakeBackup = chkBackup.Checked,
        RemoveCustom = optionChecks["custom"].Checked,
        ReplaceReviewers = optionChecks["reviewers"].Checked,
        Reviewer = txtReviewer.Text.Trim(),
        StripImageMeta = optionChecks["images"].Checked,
        CleanEmbedded = optionChecks["embedded"].Checked,
        OfficeLikeZip = optionChecks["zip"].Checked,
        StripAiUtm = optionChecks["utm"].Checked,
        RemoveLocalTraces = optionChecks["traces"].Checked,
        RemoveZoneId = optionChecks["zone"].Checked,
        SetFileTimes = optionChecks["filetimes"].Checked,
        OfficeResave = chkOffice.Checked && chkOffice.Enabled,
        Text = new TextFixOptions
        {
            FixDashes = optionChecks["textDash"].Checked,
            DashReplacement = cmbDash.SelectedIndex == 1 ? "-" : "–",
            RenameFiles = optionChecks["textRename"].Checked,
            RemoveMarkdown = optionChecks["textMd"].Checked,
            RemoveChatPhrases = optionChecks["textChat"].Checked,
            FillPlaceholders = optionChecks["textPh"].Checked,
            CleanAltText = optionChecks["altText"].Checked,
        },
    };

    /// <summary>Главное действие: подставить значения из настроек и сохранить.</summary>
    void CleanFiles(List<FileEntry> targets)
    {
        if (entries.Count == 0) { OpenFolder(); return; }
        if (!ApplyBulk(targets)) return;
        SaveFiles(targets);
    }

    void SaveFiles(List<FileEntry> targets)
    {
        gridProps.EndEdit();
        targets = targets.Where(e => e.Result.Error == null).ToList();
        if (targets.Count == 0) return;

        var bad = new List<string>();
        foreach (var en in targets)
            foreach (var k in new[] { Fields.Created, Fields.Modified })
            {
                var v = en.Edited.Get(k);
                if (v != "" && !Fields.TryParseLocal(v, out _))
                    bad.Add($"{Path.GetFileName(en.Path)}: «{Fields.Label(k)}» = {v}");
            }
        if (bad.Count > 0)
        {
            Dialogs.Choose(this, Font, "MetaCleaner", "Неверный формат дат (нужно ГГГГ-ММ-ДД ЧЧ:ММ):\n\n" + string.Join("\n", bad.Take(10)), "OK");
            detailTabs.SelectedIndex = 1;
            return;
        }

        var o = CollectOptions();
        var where = o.InPlace
            ? (o.MakeBackup
                ? $"Исходные файлы будут перезаписаны. Резервные копии — в папке\n{SaveOptions.DefaultBackupFolder}"
                : "Исходные файлы будут перезаписаны БЕЗ резервных копий.")
            : "Очищенные копии будут сохранены в подпапку «cleaned». Исходные файлы не изменятся.";
        var extra = o.OfficeResave ? "\n\nФайлы будут пересохранены через Microsoft Office — закройте их в Office." : "";
        if (Dialogs.Choose(this, Font, "MetaCleaner", $"Очистить и сохранить {targets.Count} файл(ов)?\n\n{where}{extra}",
                "Очистить", "Отмена") != 0) return;

        if (o.Text.RemoveChatPhrases)
        {
            var keep = ConfirmChatPhrases(targets);
            if (keep == null) return;
            o.Text.KeepPhrases = keep;
        }

        var jobs = targets.Select(e => (Entry: e, Props: e.Edited.Clone())).ToList();
        var results = new List<(FileEntry Entry, SaveResult? Res, string? Error, InspectResult? After)>();
        SetBusy(true, jobs.Count, "Очистка");
        Log($"--- Очистка {jobs.Count} файл(ов) ---");

        var thread = new Thread(() =>
        {
            OfficeSession? office = o.OfficeResave ? new OfficeSession() : null;
            try
            {
                int i = 0;
                foreach (var (en, props) in jobs)
                {
                    try
                    {
                        var r = Cleaner.SaveFile(en.Path, en.Root, props, o, office);
                        results.Add((en, r, null, Inspector.InspectFile(r.OutputPath)));
                    }
                    catch (Exception ex) { results.Add((en, null, ex.Message, null)); }
                    int done = ++i;
                    BeginInvoke((MethodInvoker)(() =>
                    {
                        progress.Value = Math.Min(progress.Maximum, done);
                        status.Text = $"Очистка: {done} из {jobs.Count}…";
                    }));
                }
            }
            finally { office?.Dispose(); }
            BeginInvoke((MethodInvoker)(() => SaveDone(results, o)));
        });
        thread.SetApartmentState(ApartmentState.STA); // нужно для автоматизации Office
        thread.IsBackground = true;
        thread.Start();
    }

    /// <summary>Найденные фразы чата — на подтверждение. Возвращает фразы, которые нужно оставить, или null — отмена.</summary>
    HashSet<string>? ConfirmChatPhrases(List<FileEntry> targets)
    {
        var found = new List<(string File, string Phrase)>();
        foreach (var en in targets)
        {
            try
            {
                foreach (var ph in TextFixer.FindChatPhrases(en.Path)) found.Add((Path.GetFileName(en.Path), ph));
            }
            catch { /* файл не читается — ошибка будет показана при сохранении */ }
        }
        var keep = new HashSet<string>(StringComparer.Ordinal);
        if (found.Count == 0) return keep;
        var keepIdx = Dialogs.ChatPhrases(this, Font, found);
        if (keepIdx == null) return null;
        foreach (var i in keepIdx) keep.Add(found[i].Phrase);
        return keep;
    }

    void SaveDone(List<(FileEntry Entry, SaveResult? Res, string? Error, InspectResult? After)> results, SaveOptions o)
    {
        SetBusy(false, 0, "");
        int ok = 0, fail = 0;
        static int CountTraces(InspectResult r) => r.Findings.Count(f => f.Severity >= Severity.Medium);
        int was = results.Where(x => x.After != null).Sum(x => CountTraces(x.Entry.Result));
        int now = results.Where(x => x.After != null).Sum(x => CountTraces(x.After!));
        var leftKinds = results.Where(x => x.After != null)
            .SelectMany(x => x.After!.Findings.Where(f => f.Severity >= Severity.Medium))
            .GroupBy(f => f.Message.Split(':')[0]).Select(g => $"• {g.Key} ({g.Count()})").Take(6).ToList();

        foreach (var (en, res, err, after) in results)
        {
            var name = Path.GetFileName(en.Path);
            if (err != null || res == null)
            {
                fail++;
                Log($"✖ {name}: ОШИБКА — {err}. Исходный файл не изменён.");
                continue;
            }
            ok++;
            Log($"✔ {name} → {res.OutputPath}");
            foreach (var a in res.Actions) Log("    • " + a);
            if (res.BackupPath != null) Log("    • резервная копия: " + res.BackupPath);
            if (after != null)
            {
                var left = after.Findings.Where(f => f.Severity >= Severity.Medium).ToList();
                Log(left.Count == 0 ? "    Проверка после сохранения: значимых следов не найдено."
                    : $"    Проверка после сохранения — осталось {left.Count}:");
                foreach (var f in left) Log($"      [{Finding.SeverityName(f.Severity)}] {f.Message} — {f.Fix}");
                if (o.InPlace)
                {
                    en.Path = res.OutputPath;
                    en.Result = after;
                    en.Original = after.Props.Clone();
                    en.Edited = after.Props.Clone();
                }
            }
        }
        Log($"--- Готово: {ok} успешно, {fail} с ошибками. Следов (средний и высокий уровень): было {was} → стало {now} ---");
        RefreshAll();
        if (ok == 0)
        {
            detailTabs.SelectedIndex = 2;
            Dialogs.Choose(this, Font, "MetaCleaner", $"Не удалось сохранить ни одного файла (ошибок: {fail}). Подробности — во вкладке «Журнал».", "OK");
            return;
        }

        var text = $"Готово: {ok} файл(ов)" + (o.InPlace ? " перезаписано" : $" сохранено в «{o.OutputFolderName}»") +
                   (fail > 0 ? $", ошибок: {fail}" : "") + ".\n\n" +
                   $"Следов среднего и высокого уровня: было {was} → стало {now}." +
                   (leftKinds.Count > 0 ? "\n\nОсталось:\n" + string.Join("\n", leftKinds) : "");
        if (o.InPlace)
        {
            if (Dialogs.Choose(this, Font, "MetaCleaner", text, "Закрыть", "Открыть журнал") == 1) detailTabs.SelectedIndex = 2;
            return;
        }

        var outDirs = results.Where(r => r.Res != null).Select(r => Path.GetDirectoryName(r.Res!.OutputPath)!)
            .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        switch (Dialogs.Choose(this, Font, "MetaCleaner", text, "Открыть папку", "Проверить очищенные копии", "Закрыть"))
        {
            case 0:
                foreach (var d in outDirs.Take(3)) Shell("explorer.exe", $"\"{d}\"");
                break;
            case 1:
                foreach (var en in entries) en.Edited = en.Original.Clone();
                entries.Clear();
                RefreshAll();
                AddPaths(results.Where(r => r.Res != null).Select(r => r.Res!.OutputPath).ToList());
                break;
        }
    }

    // ======================= служебное =======================

    async Task<T> RunBusy<T>(int total, string what, Func<Action<int>, T> work)
    {
        SetBusy(true, total, what);
        try
        {
            return await Task.Run(() => work(n => BeginInvoke((MethodInvoker)(() =>
            {
                progress.Value = Math.Min(progress.Maximum, n);
                status.Text = $"{what}: {n} из {total}…";
            }))));
        }
        finally { SetBusy(false, 0, ""); }
    }

    void SetBusy(bool on, int total, string what)
    {
        busy = on;
        progress.Visible = on;
        if (on)
        {
            progress.Maximum = Math.Max(1, total);
            progress.Value = 0;
            status.Text = what + "…";
            Cursor = Cursors.WaitCursor;
        }
        else
        {
            Cursor = Cursors.Default;
            UpdateStatus();
        }
        toolbar.Enabled = !on;
        settingsPanel.Enabled = !on;
        gridProps.ReadOnly = on;
    }

    void Log(string line) => logBox.AppendText($"[{DateTime.Now:HH:mm:ss}] {line}{Environment.NewLine}");

    static void Shell(string file, string? args = null)
    {
        try { Process.Start(new ProcessStartInfo(file, args ?? "") { UseShellExecute = true }); } catch { }
    }

    void ExportCsv()
    {
        if (entries.Count == 0) { status.Text = "Список пуст — экспортировать нечего."; return; }
        using var d = new SaveFileDialog { Filter = "CSV (Excel)|*.csv", FileName = $"metacleaner_{DateTime.Now:yyyy-MM-dd_HHmm}.csv" };
        if (d.ShowDialog(this) != DialogResult.OK) return;
        static string Q(object? v) => "\"" + (v?.ToString() ?? "").Replace("\"", "\"\"") + "\"";
        var sb = new StringBuilder();
        var head = new List<string> { "Путь", "Тип", "Следы" };
        head.AddRange(Fields.All.Select(f => f.Label));
        head.Add("Найдено");
        sb.AppendLine(string.Join(";", head.Select(Q)));
        foreach (var en in entries)
        {
            var row = new List<string> { en.Path, Fields.KindName(en.Kind), ScoreText(en.Result).TrimStart('●', '✓', ' ') };
            row.AddRange(Fields.All.Select(f => en.Edited.Get(f.Key)));
            row.Add(string.Join(" | ", en.Result.Findings.Where(f => f.Severity >= Severity.Low)
                .Select(f => $"[{Finding.SeverityName(f.Severity)}] {f.Message}")));
            sb.AppendLine(string.Join(";", row.Select(Q)));
        }
        File.WriteAllText(d.FileName, sb.ToString(), new UTF8Encoding(true));
        Log("Экспортировано: " + d.FileName);
    }
}
