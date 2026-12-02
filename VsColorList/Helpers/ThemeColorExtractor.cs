using System;
using System.Collections.Generic;
using System.Drawing;
using Microsoft.VisualStudio.Shell;

namespace VsColorList.Helpers
{
    public static class ThemeColorExtractor
    {
        public static List<Models.ColorItem> GetAllThemeColors()
        {
            var service = ServiceProvider.GlobalProvider.GetService(typeof(SVsColorThemeService)) as IVsColorThemeService;

            if (service == null)
            {
                throw new InvalidOperationException("The Visual Studio color theme service is unavailable.");
            }

            var colors = new Dictionary<string, Models.ColorItem>();

            for (var themeIndex = 0; themeIndex < service.Themes.Count; themeIndex++)
            {
                var theme = service.Themes[themeIndex];
                var themeName = string.IsNullOrWhiteSpace(theme.Name) ? theme.ThemeId.ToString() : theme.Name;

                for (var colorIndex = 0; colorIndex < service.ColorNames.Count; colorIndex++)
                {
                    var colorName = service.ColorNames[colorIndex];
                    var entry = theme[colorName];

                    if (entry == null)
                    {
                        continue;
                    }

                    if (entry.BackgroundType != 0)
                    {
                        AddColor(colors, colorName, "Background", themeName, entry.Background);
                    }

                    if (entry.ForegroundType != 0)
                    {
                        AddColor(colors, colorName, "Foreground", themeName, entry.Foreground);
                    }
                }
            }

            return new List<Models.ColorItem>(colors.Values);
        }

        private static void AddColor(
            IDictionary<string, Models.ColorItem> colors,
            ColorName colorName,
            string valueType,
            string themeName,
            uint value)
        {
            var id = colorName.Category + "|" + colorName.Name + "|" + valueType;
            Models.ColorItem item;

            if (!colors.TryGetValue(id, out item))
            {
                item = new Models.ColorItem
                {
                    Name = colorName.Name,
                    Category = colorName.Category,
                    Type = valueType
                };

                colors.Add(id, item);
            }

            item.Colors[themeName] = ToColor(value);
        }

        private static Color ToColor(uint rgba)
        {
            return Color.FromArgb(
                (byte)(rgba >> 24),
                (byte)rgba,
                (byte)(rgba >> 8),
                (byte)(rgba >> 16));
        }
    }

    [System.Runtime.InteropServices.ComImport]
    [System.Runtime.InteropServices.Guid("0D915B59-2ED7-472A-9DE8-9161737EA1C5")]
    [System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)]
    public interface SVsColorThemeService
    {
    }

    [System.Runtime.InteropServices.ComImport]
    [System.Runtime.InteropServices.Guid("EAB552CF-7858-4F05-8435-62DB6DF60684")]
    [System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)]
    public interface IVsColorThemeService
    {
        IVsColorThemes Themes { [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Interface)] get; }
        IVsColorNames ColorNames { [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Interface)] get; }
        IVsColorTheme CurrentTheme { [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Interface)] get; }
        void NotifyExternalThemeChanged();
        uint GetCurrentVsColorValue(int vsSysColor);
        uint GetCurrentColorValue(ref Guid category, [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.LPWStr)] string name, uint colorType);
        uint GetCurrentEncodedColor(ref Guid category, [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.LPWStr)] string name, uint colorType);
    }

    [System.Runtime.InteropServices.ComImport]
    [System.Runtime.InteropServices.Guid("98192AFE-75B9-4347-82EC-FF312C1995D8")]
    [System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)]
    public interface IVsColorThemes
    {
        IVsColorTheme this[int index] { [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Interface)] get; }
        int Count { get; }
        IVsColorTheme GetThemeFromId(Guid themeId);
    }

    [System.Runtime.InteropServices.ComImport]
    [System.Runtime.InteropServices.Guid("92144F7A-61DE-439B-AA66-13BE7CDEC857")]
    [System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)]
    public interface IVsColorNames
    {
        ColorName this[int index] { get; }
        int Count { get; }
        ColorName GetNameFromVsColor(int vsSysColor);
    }

    [System.Runtime.InteropServices.ComImport]
    [System.Runtime.InteropServices.Guid("413D8344-C0DB-4949-9DBC-69C12BADB6AC")]
    [System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)]
    public interface IVsColorTheme
    {
        IVsColorEntry this[ColorName name] { [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Interface)] get; }
        Guid ThemeId { get; }
        string Name { [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.BStr)] get; }
        bool IsUserVisible { get; }
        void Apply();
    }

    [System.Runtime.InteropServices.ComImport]
    [System.Runtime.InteropServices.Guid("BBE70639-7AD9-4365-AE36-9877AF2F973B")]
    [System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)]
    public interface IVsColorEntry
    {
        ColorName ColorName { get; }
        byte BackgroundType { get; }
        byte ForegroundType { get; }
        uint Background { get; }
        uint Foreground { get; }
        uint BackgroundSource { get; }
        uint ForegroundSource { get; }
    }

    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, Pack = 8)]
    public struct ColorName
    {
        public Guid Category;

        [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.BStr)]
        public string Name;
    }
}
