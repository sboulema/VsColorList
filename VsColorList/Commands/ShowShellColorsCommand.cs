using Microsoft.VisualStudio.Extensibility;
using Microsoft.VisualStudio.Extensibility.Commands;
using System.Threading;
using System.Threading.Tasks;
using VsColorList.ToolWindows;

namespace VsColorList.Commands;

[VisualStudioContribution]
public class ShowShellColorsCommand : Command
{
    public override CommandConfiguration CommandConfiguration => new("Show Shell Colors")
    {
        Placements = [CommandPlacement.KnownPlacements.ToolsMenu]
    };

    public override async Task ExecuteCommandAsync(
        IClientContext context,
        CancellationToken cancellationToken)
        => await Extensibility.Shell()
            .ShowToolWindowAsync<ShellColorsToolWindow>(true, cancellationToken);
}