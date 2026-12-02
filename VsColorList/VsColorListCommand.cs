using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.VisualStudio.Extensibility;
using Microsoft.VisualStudio.Extensibility.Commands;
using Microsoft.VisualStudio.Extensibility.Shell;
using Microsoft.VisualStudio.Extensibility.VSSdkCompatibility;
using Microsoft.VisualStudio.Threading;
using Newtonsoft.Json;
using VsColorList.Helpers;

namespace VsColorList
{
    [VisualStudioContribution]
    internal sealed class VsColorListCommand : Command
    {
        private readonly AsyncServiceProviderInjection<SVsColorThemeService, IVsColorThemeService> colorThemeService;
        private readonly JoinableTaskFactory joinableTaskFactory;

        public VsColorListCommand(
            AsyncServiceProviderInjection<SVsColorThemeService, IVsColorThemeService> colorThemeService,
            JoinableTaskFactory joinableTaskFactory)
        {
            this.colorThemeService = colorThemeService;
            this.joinableTaskFactory = joinableTaskFactory;
        }

        public override CommandConfiguration CommandConfiguration => new(displayName: "Export Visual Studio Theme Colors")
        {
            Placements = [CommandPlacement.KnownPlacements.ExtensionsMenu],
            Icon = new(ImageMoniker.KnownValues.Extension, IconSettings.IconAndText),
        };

        public override async Task ExecuteCommandAsync(IClientContext context, CancellationToken cancellationToken)
        {
            await this.joinableTaskFactory.SwitchToMainThreadAsync(cancellationToken);

            var service = await this.colorThemeService.GetServiceAsync();
            var colors = ThemeColorExtractor.GetAllThemeColors(service);

            var filePath = await Task.Run(() =>
            {
                var excelPath = ExcelHelper.WriteToExcel(colors);
                var json = JsonConvert.SerializeObject(colors, Formatting.Indented);
                File.WriteAllText(Path.ChangeExtension(excelPath, "json"), json);

                return excelPath;
            }, cancellationToken);

            await this.Extensibility.Shell().ShowPromptAsync(
                $"Theme colors exported to {filePath}",
                PromptOptions.OK,
                cancellationToken);
        }
    }
}