using Microsoft.VisualStudio.Extensibility;
using Microsoft.VisualStudio.Extensibility.ToolWindows;
using Microsoft.VisualStudio.RpcContracts.RemoteUI;
using System.Threading;
using System.Threading.Tasks;

namespace VsColorList.ToolWindows;

[VisualStudioContribution]
public class ShellColorsToolWindow : ToolWindow
{
    private readonly ShellColorsControl content = new();

    public ShellColorsToolWindow(VisualStudioExtensibility extensibility)
        : base(extensibility)
    {
        Title = "Shell Colors";
    }

    public override ToolWindowConfiguration ToolWindowConfiguration => new()
    {
        Placement = ToolWindowPlacement.DocumentWell
    };

    public override Task<IRemoteUserControl> GetContentAsync(
        CancellationToken cancellationToken)
    {
        return Task.FromResult<IRemoteUserControl>(content);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            content.Dispose();
        }

        base.Dispose(disposing);
    }
}