using System.Text;
using Xunit;

namespace EXLSXS.Host.Tests;

public class ExcelDisabledItemsTests
{
    private const string InstalledDll = @"C:\Users\am81335\AppData\Local\EXLSXS\current\vsto\EXLSXS.dll";

    private static byte[] Entry(string text) => Encoding.Unicode.GetBytes(text);

    // 実機で見つかった記録の形 (小文字のパスの前後に記号と名前が付く) でも、大文字小文字を問わず一致する。
    [Fact]
    public void IsEntryFor_MatchesRecordedPathIgnoringCase()
    {
        var entry = Entry(@"|c:\users\am81335\appdata\local\exlsxs\current\vsto\exlsxs.dllexlsxs");

        Assert.True(ExcelDisabledItems.IsEntryFor(entry, InstalledDll));
    }

    // 開発ビルドや他のアドインの記録を消すと、利用者が意図して無効にした状態を壊す。
    [Theory]
    [InlineData(@"|c:\users\imt\dev\exlsxs\exlsxs\bin\debug\exlsxs.dllexlsxs")]
    [InlineData(@"|c:\program files\other\other.dllother")]
    public void IsEntryFor_IgnoresOtherAddIns(string text)
    {
        Assert.False(ExcelDisabledItems.IsEntryFor(Entry(text), InstalledDll));
    }

    [Fact]
    public void IsEntryFor_RejectsEmptyInput()
    {
        Assert.False(ExcelDisabledItems.IsEntryFor([], InstalledDll));
        Assert.False(ExcelDisabledItems.IsEntryFor(Entry("x"), " "));
    }

    // 更新では解除し、起動のたびの確認では解除しない。後者まで解除すると、落ちるアドインが毎回戻る。
    [Fact]
    public void ShouldClear_OnInstallAndUpdateOnly()
    {
        Assert.True(ExcelDisabledItems.ShouldClear(AddInRegistrationMode.ForceEnabled));
        Assert.True(ExcelDisabledItems.ShouldClear(AddInRegistrationMode.AfterUpdate));
        Assert.False(ExcelDisabledItems.ShouldClear(AddInRegistrationMode.PreserveLoadBehavior));
    }
}
