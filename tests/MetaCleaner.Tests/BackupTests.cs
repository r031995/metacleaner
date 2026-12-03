using MetaCleaner.Core;
using Xunit;

namespace MetaCleaner.Tests;

public class BackupTests : IDisposable
{
    readonly string dir = Path.Combine(Path.GetTempPath(), "mc-test-" + Guid.NewGuid().ToString("N"));

    public BackupTests() => Directory.CreateDirectory(dir);
    public void Dispose() { try { Directory.Delete(dir, true); } catch { } }

    string MakeDoc()
    {
        var path = Path.Combine(dir, "docs", "lecture.docx");
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllBytes(path, Docs.Word(Docs.WPara("Текст")).ToBytes(true));
        return path;
    }

    [Fact]
    public void InPlace_BackupGoesToBackupFolder_NotNextToDocument()
    {
        var src = MakeDoc();
        var backups = Path.Combine(dir, "backups");
        var o = new SaveOptions { InPlace = true, MakeBackup = true, BackupFolder = backups };
        var props = new DocProps { [Fields.Creator] = "Иванов И. И." };

        var res = Cleaner.SaveFile(src, Path.GetDirectoryName(src)!, props, o, null);

        Assert.NotNull(res.BackupPath);
        Assert.StartsWith(backups, res.BackupPath);
        Assert.True(File.Exists(res.BackupPath));
        Assert.Single(Directory.GetFiles(Path.GetDirectoryName(src)!)); // рядом — только сам документ
    }

    [Fact]
    public void InPlace_WithoutBackup_LeavesNoCopies()
    {
        var src = MakeDoc();
        var before = Directory.GetFiles(Path.GetTempPath(), "metacleaner-*").Length;
        var o = new SaveOptions { InPlace = true, MakeBackup = false, BackupFolder = Path.Combine(dir, "backups") };

        var res = Cleaner.SaveFile(src, Path.GetDirectoryName(src)!, new DocProps(), o, null);

        Assert.Null(res.BackupPath);
        Assert.False(Directory.Exists(o.BackupFolder));
        Assert.Equal(before, Directory.GetFiles(Path.GetTempPath(), "metacleaner-*").Length);
    }

    [Fact]
    public void BackupNames_DoNotCollide()
    {
        var backups = Path.Combine(dir, "backups");
        var first = Cleaner.BackupPathFor(Path.Combine(dir, "a.docx"), backups);
        Directory.CreateDirectory(Path.GetDirectoryName(first)!);
        File.WriteAllText(first, "");
        var second = Cleaner.BackupPathFor(Path.Combine(dir, "other", "a.docx"), backups);
        Assert.NotEqual(first, second);
        Assert.EndsWith("a (2).docx", second);
    }
}
