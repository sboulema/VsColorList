
using Microsoft.Internal.VisualStudio.Shell.Interop;
using Microsoft.VisualStudio.Extensibility;
using Microsoft.VisualStudio.Extensibility.Commands;
using Microsoft.VisualStudio.Extensibility.Shell;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Threading;
using Newtonsoft.Json;
using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using VsColorList.Helpers;

namespace VsColorList
{
    [VisualStudioContribution]
    internal sealed class VsColorListCommand : Command
    {
        private readonly JoinableTaskFactory joinableTaskFactory;

        public VsColorListCommand(JoinableTaskFactory joinableTaskFactory)
        {
            this.joinableTaskFactory = joinableTaskFactory;
        }

        public override CommandConfiguration CommandConfiguration => new(displayName: "Export Visual Studio Theme Colors")
        {
            Placements = [CommandPlacement.KnownPlacements.ExtensionsMenu],
            Icon = new(ImageMoniker.KnownValues.ColorPalette, IconSettings.IconAndText),
        };

        public override async Task ExecuteCommandAsync(
            IClientContext context,
            CancellationToken cancellationToken)
        {
            await this.joinableTaskFactory.SwitchToMainThreadAsync(cancellationToken);

            var service = ServiceProvider.GlobalProvider
                .GetService(typeof(SVsColorThemeService)) as IVsColorThemeService;

            if (service is null)
            {
                throw new InvalidOperationException("Could not retrieve IVsColorThemeService.");
            }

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
