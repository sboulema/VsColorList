using System.IO;
using System.Threading.Tasks;
using Community.VisualStudio.Toolkit;
using Microsoft.VisualStudio.Shell;
using Newtonsoft.Json;
using VsColorList.Helpers;

namespace VsColorList
{
    [Command(0x0100)]
    internal sealed class VsColorListCommand : BaseCommand<VsColorListCommand>
    {
        protected override async Task ExecuteAsync(OleMenuCmdEventArgs e)
        {
            await VS.StatusBar.ShowProgressAsync("Getting colors for all Visual Studio themes", 1, 2);

            var colors = ThemeColorExtractor.GetAllThemeColors();

            await VS.StatusBar.ShowProgressAsync("Writing colors to Excel and JSON", 2, 2);

            var filePath = ExcelHelper.WriteToExcel(colors);
            var json = JsonConvert.SerializeObject(colors, Formatting.Indented);
            File.WriteAllText(Path.ChangeExtension(filePath, "json"), json);

            await VS.MessageBox.ShowAsync(filePath);
        }
    }
}
