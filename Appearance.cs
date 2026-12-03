using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace ExcelCrosshair
{
    internal enum FocusShape { Cross, Horizontal, Vertical }
    internal enum FocusStyle { WideStripe, Hollow, Line }

    internal sealed class HighlightAppearance
    {
        internal static readonly HighlightAppearance Default = new HighlightAppearance(System.Drawing.Color.FromArgb(59, 122, 224), 55);
        internal readonly Color Color;
        internal readonly byte Alpha;
        internal readonly FocusShape Shape;
        internal readonly FocusStyle Style;
        internal readonly int Thickness;
        internal readonly bool HighlightActiveArea, HighlightEditingArea;
        internal HighlightAppearance(Color color, byte alpha, FocusShape shape = FocusShape.Cross,
            FocusStyle style = FocusStyle.WideStripe, int thickness = 2, bool highlightActiveArea = false, bool highlightEditingArea = false)
        {
            Color = System.Drawing.Color.FromArgb(color.R, color.G, color.B);
            Alpha = alpha; Shape = shape; Style = style;
            Thickness = Math.Max(1, Math.Min(3, thickness));
            HighlightActiveArea = highlightActiveArea; HighlightEditingArea = highlightEditingArea;
        }
        internal byte EffectiveAlpha { get { return Style == FocusStyle.WideStripe ? Alpha : (byte)255; } }
        internal bool FillActiveArea { get { return Style == FocusStyle.WideStripe && HighlightActiveArea; } }
        internal bool FillEditingArea { get { return Style == FocusStyle.WideStripe && !HighlightActiveArea && HighlightEditingArea; } }
        internal string GeometryKey { get { return "/" + (int)Shape + "/" + (int)Style + "/" + Thickness + "/" + FillActiveArea + "/" + FillEditingArea; } }
        internal int Strength { get { return (int)Math.Round(Alpha * 100.0 / 255); } }
        internal string Hex { get { return "#" + Color.R.ToString("X2") + Color.G.ToString("X2") + Color.B.ToString("X2"); } }
        internal uint ColorRef { get { return (uint)(Color.R | (Color.G << 8) | (Color.B << 16)); } }
        internal bool SameAs(HighlightAppearance other)
        {
            return other != null && Color.ToArgb() == other.Color.ToArgb() && Alpha == other.Alpha
                && Shape == other.Shape && Style == other.Style && Thickness == other.Thickness
                && HighlightActiveArea == other.HighlightActiveArea && HighlightEditingArea == other.HighlightEditingArea;
        }
        internal HighlightAppearance WithStrength(int percent)
        {
            percent = Math.Max(0, Math.Min(100, percent));
            return new HighlightAppearance(Color, (byte)Math.Round(percent * 255.0 / 100), Shape, Style, Thickness, HighlightActiveArea, HighlightEditingArea);
        }
        internal HighlightAppearance WithColor(Color color)
        { return new HighlightAppearance(color, Alpha, Shape, Style, Thickness, HighlightActiveArea, HighlightEditingArea); }
        internal HighlightAppearance WithOptions(FocusShape shape, FocusStyle style, int thickness, bool active, bool editing)
        { return new HighlightAppearance(Color, Alpha, shape, style, thickness, active, editing); }
        internal static bool TryColor(string value, out Color color)
        {
            int rgb;
            color = Default.Color;
            if (String.IsNullOrEmpty(value) || value.Length != 7 || value[0] != '#'
                || !Int32.TryParse(value.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out rgb)) return false;
            color = System.Drawing.Color.FromArgb((rgb >> 16) & 255, (rgb >> 8) & 255, rgb & 255);
            return true;
        }
    }

    [DataContract]
    internal sealed class UserSettings
    {
        [DataMember(IsRequired = true)] public string ColorHex;
        [DataMember(IsRequired = true)] public int Opacity;
        [DataMember(IsRequired = true)] public bool Enabled;
        [DataMember(EmitDefaultValue = false)] public int? Shape;
        [DataMember(EmitDefaultValue = false)] public int? Style;
        [DataMember(EmitDefaultValue = false)] public int? Thickness;
        [DataMember(EmitDefaultValue = false)] public bool? HighlightActiveArea;
        [DataMember(EmitDefaultValue = false)] public bool? HighlightEditingArea;
        internal static UserSettings Default
        {
            get { return From(HighlightAppearance.Default, true); }
        }
        internal static UserSettings From(HighlightAppearance appearance, bool enabled)
        {
            return new UserSettings { ColorHex = appearance.Hex, Opacity = appearance.Alpha, Enabled = enabled,
                Shape = (int)appearance.Shape, Style = (int)appearance.Style, Thickness = appearance.Thickness,
                HighlightActiveArea = appearance.HighlightActiveArea, HighlightEditingArea = appearance.HighlightEditingArea };
        }
        internal bool TryAppearance(out HighlightAppearance appearance)
        {
            Color color;
            appearance = HighlightAppearance.Default;
            if (Opacity < 0 || Opacity > 255 || (Shape.HasValue && (Shape < 0 || Shape > 2))
                || (Style.HasValue && (Style < 0 || Style > 2)) || (Thickness.HasValue && (Thickness < 1 || Thickness > 3))
                || !HighlightAppearance.TryColor(ColorHex, out color)) return false;
            appearance = new HighlightAppearance(color, (byte)Opacity, (FocusShape)(Shape ?? 0), (FocusStyle)(Style ?? 0),
                Thickness ?? 2, HighlightActiveArea ?? false, HighlightEditingArea ?? false);
            return true;
        }
        internal HighlightAppearance Appearance
        {
            get { HighlightAppearance value; return TryAppearance(out value) ? value : HighlightAppearance.Default; }
        }
    }

    internal static class SettingsStore
    {
        internal static string DefaultPath
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelCrosshair", "settings.json"); }
        }
        internal static UserSettings Load(string path, out string warning)
        {
            warning = null;
            try
            {
                if (!File.Exists(path)) return UserSettings.Default;
                using (FileStream stream = File.OpenRead(path))
                {
                    if (stream.Length > 16384) throw new SerializationException("Settings too large.");
                    // Preserve settings saved by UTF-8 editors which include
                    // a BOM; the JSON serializer expects the first JSON token.
                    bool bom = stream.Length >= 3 && stream.ReadByte() == 0xEF && stream.ReadByte() == 0xBB && stream.ReadByte() == 0xBF;
                    stream.Position = bom ? 3 : 0;
                    UserSettings settings = (UserSettings)new DataContractJsonSerializer(typeof(UserSettings)).ReadObject(stream);
                    HighlightAppearance appearance;
                    if (settings == null || !settings.TryAppearance(out appearance)) throw new SerializationException("Invalid appearance.");
                    return settings;
                }
            }
            catch (Exception error)
            {
                if (!(error is IOException) && !(error is UnauthorizedAccessException)
                    && !(error is SerializationException) && !(error is System.Xml.XmlException)
                    && !(error is System.Security.SecurityException)) throw;
                warning = "设置无法读取，已使用默认颜色。";
                Log.Record("[Settings] Load failed: " + error.GetType().Name);
                return UserSettings.Default;
            }
        }
        internal static bool Save(string path, UserSettings settings, out string warning)
        {
            warning = null;
            string temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path)));
                using (FileStream stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    new DataContractJsonSerializer(typeof(UserSettings)).WriteObject(stream, settings);
                    stream.Flush(true);
                }
                if (File.Exists(path)) File.Replace(temporary, path, null);
                else File.Move(temporary, path);
                return true;
            }
            catch (Exception error)
            {
                if (!(error is IOException) && !(error is UnauthorizedAccessException)
                    && !(error is SerializationException) && !(error is System.Security.SecurityException)) throw;
                warning = "设置未能保存；本次调整仍已生效。";
                Log.Record("[Settings] Save failed: " + error.GetType().Name);
                return false;
            }
            finally
            {
                try { if (File.Exists(temporary)) File.Delete(temporary); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }
    }

    internal static class HighlightPalette
    {
        internal static readonly Color[] Theme = {
            Color.FromArgb(255, 255, 255), Color.FromArgb(31, 41, 51), Color.FromArgb(68, 84, 106),
            Color.FromArgb(182, 201, 224), Color.FromArgb(59, 122, 224), Color.FromArgb(224, 147, 62),
            Color.FromArgb(140, 150, 162), Color.FromArgb(230, 196, 76), Color.FromArgb(70, 165, 184), Color.FromArgb(87, 155, 116)
        };
        internal static readonly string[] Names = { "白色", "深灰", "藏蓝", "灰蓝", "蓝色", "橙色", "灰色", "黄色", "青色", "绿色" };
        internal static readonly Color[] Standard = {
            Color.FromArgb(192, 45, 50), Color.FromArgb(231, 79, 62), Color.FromArgb(236, 147, 51),
            Color.FromArgb(240, 202, 65), Color.FromArgb(149, 188, 75), Color.FromArgb(54, 145, 90),
            Color.FromArgb(54, 164, 181), Color.FromArgb(59, 122, 224), Color.FromArgb(56, 77, 145), Color.FromArgb(137, 79, 160)
        };
        // A separate base row, followed by the same hue's light-to-dark shades.
        internal static Color Tone(int column, int row)
        {
            Color color = Theme[column];
            if (row == 0) return color;
            if (column == 0)
            {
                int gray = new[] { 0, 242, 217, 191, 153, 102 }[row];
                return Color.FromArgb(gray, gray, gray);
            }
            if (column == 1)
            {
                int gray = new[] { 0, 209, 160, 110, 67, 10 }[row];
                return Color.FromArgb(gray, gray, gray);
            }
            double amount = new[] { 0.0, .82, .60, .35, -.22, -.45 }[row];
            return Color.FromArgb(Blend(color.R, amount), Blend(color.G, amount), Blend(color.B, amount));
        }
        private static int Blend(int value, double amount)
        {
            return (int)Math.Round(amount >= 0 ? value + (255 - value) * amount : value * (1 + amount));
        }
    }
}
