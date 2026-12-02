using Microsoft.Internal.VisualStudio.Shell.Interop;
using System;
using System.Collections.Generic;
using System.Drawing;
using VsColorList.Models;

namespace VsColorList.Helpers
{
    public static class ThemeColorExtractor
    {
        public static List<ColorItem> GetAllThemeColors(IVsColorThemeService service)
        {
            if (service == null)
            {
                throw new ArgumentNullException(nameof(service));
            }

            var colors = new Dictionary<string, Models.ColorItem>();

            for (var themeIndex = 0; themeIndex < service.Themes.Count; themeIndex++)
            {
                var theme = service.Themes[themeIndex];
                var themeName = string.IsNullOrWhiteSpace(theme.Name) ? theme.ThemeId.ToString() : theme.Name;

                if (string.Equals(themeName, "Use system setting"))
                {
                    continue;
                }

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
}