using Microsoft.Internal.VisualStudio.Shell.Interop;
using System;
using System.Collections.Generic;
using System.Drawing;
using VsColorList.Models;

namespace VsColorList.Helpers;

public static class ThemeColorExtractor
{
    public static List<ColorItem> GetAllThemeColors(IVsColorThemeService service)
    {
        if (service == null)
        {
            throw new ArgumentNullException(nameof(service));
        }

        var colors = new Dictionary<string, ColorItem>();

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

        return [.. colors.Values];
    }

    private static void AddColor(
        IDictionary<string, ColorItem> colors,
        ColorName colorName,
        string valueType,
        string themeName,
        uint value)
    {
        var id = colorName.Category + "|" + colorName.Name + "|" + valueType;

        if (!colors.TryGetValue(id, out ColorItem item))
        {
            item = new ColorItem
            {
                Name = colorName.Name,
                Category = colorName.Category,
                CategoryName = CategoryNames.TryGetValue(colorName.Category, out var categoryName) ? categoryName : string.Empty,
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

    private static readonly Dictionary<Guid, string> CategoryNames = new()
    {
        { Guid.Parse("c8887ac6-3c60-4209-9d69-8f4c12a60044"), "ACDCOverview" },
        { Guid.Parse("fb17cf37-09ea-44a4-88a6-cd806fc6a24a"), "ApplicationInsights" },
        { Guid.Parse("92d153ee-57d7-431f-a739-0931ca3f7f70"), "Cider" },
        { Guid.Parse("73708ded-2d56-4aad-b8eb-73b20d3f4bff"), "Shell" },
    };
}