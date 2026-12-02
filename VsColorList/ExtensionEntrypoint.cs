using Microsoft.VisualStudio.Extensibility;

namespace VsColorList
{
    [VisualStudioContribution]
    internal sealed class ExtensionEntrypoint : Extension
    {
        public override ExtensionConfiguration ExtensionConfiguration => new()
        {
            RequiresInProcessHosting = true,
        };
    }
}