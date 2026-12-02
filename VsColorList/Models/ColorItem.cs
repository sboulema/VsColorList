using System;
using System.Collections.Generic;
using System.Drawing;

namespace VsColorList.Models
{
    public class ColorItem
    {
        public string Name { get; set; } = string.Empty;

        public Guid? Category { get; set; }

        public string CategoryName { get; set; } = string.Empty;

        public Dictionary<string, Color> Colors { get; set; } = new Dictionary<string, Color>();

        public string Type { get; set; } = string.Empty;
    }
}