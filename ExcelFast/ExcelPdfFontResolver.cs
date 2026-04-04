namespace ExcelFast;

using PdfSharp.Fonts;

internal static class ExcelPdfFontSettings
{
    private static readonly object SyncRoot = new();

    public static void EnsureRegistered()
    {
        if (GlobalFontSettings.FontResolver != null || GlobalFontSettings.FallbackFontResolver != null)
        {
            return;
        }

        lock (SyncRoot)
        {
            if (GlobalFontSettings.FontResolver != null || GlobalFontSettings.FallbackFontResolver != null)
            {
                return;
            }

            GlobalFontSettings.FontResolver = new ExcelPdfFontResolver();
        }
    }
}

internal sealed class ExcelPdfFontResolver : IFontResolver
{
    public const string DefaultSansFontFamily = "Carlito";

    private readonly IReadOnlyDictionary<string, string> _fontPaths = DiscoverFonts();

    public byte[]? GetFont(string faceName)
    {
        if (_fontPaths.TryGetValue(faceName, out string? path) && File.Exists(path))
        {
            return File.ReadAllBytes(path);
        }

        return null;
    }

    public FontResolverInfo? ResolveTypeface(string familyName, bool bold, bool italic)
    {
        string normalized = NormalizeFamilyName(familyName);
        string[] preferredFamilies = GetPreferredFamilies(normalized);
        string styleSuffix = GetStyleSuffix(bold, italic);

        foreach (string preferredFamily in preferredFamilies)
        {
            string exactFaceName = $"{preferredFamily}-{styleSuffix}";
            if (_fontPaths.ContainsKey(exactFaceName))
            {
                return new FontResolverInfo(exactFaceName);
            }

            string regularFaceName = $"{preferredFamily}-Regular";
            if (_fontPaths.ContainsKey(regularFaceName))
            {
                return new FontResolverInfo(regularFaceName, bold, italic);
            }
        }

        string? fallbackFaceName = _fontPaths.Keys.FirstOrDefault(static key => key.EndsWith("-Regular", StringComparison.OrdinalIgnoreCase));
        return fallbackFaceName == null ? null : new FontResolverInfo(fallbackFaceName, bold, italic);
    }

    private static string[] GetPreferredFamilies(string normalizedFamilyName)
    {
        if (normalizedFamilyName.Contains("mono", StringComparison.Ordinal) ||
            normalizedFamilyName.Contains("code", StringComparison.Ordinal) ||
            normalizedFamilyName is "consolas" or "courier" or "couriernew" or "liberationmono")
        {
            return ["LiberationMono"];
        }

        if (normalizedFamilyName.Contains("serif", StringComparison.Ordinal) ||
            normalizedFamilyName is "cambria" or "caladea" or "georgia" or "times" or "timesnewroman" or "garamond")
        {
            return ["Caladea", "LiberationSerif"];
        }

        return ["Carlito", "LiberationSans"];
    }

    private static string GetStyleSuffix(bool bold, bool italic)
    {
        if (bold && italic)
        {
            return "BoldItalic";
        }

        if (bold)
        {
            return "Bold";
        }

        if (italic)
        {
            return "Italic";
        }

        return "Regular";
    }

    private static string NormalizeFamilyName(string familyName)
    {
        if (string.IsNullOrWhiteSpace(familyName))
        {
            return string.Empty;
        }

        return new string(familyName
            .Where(char.IsLetterOrDigit)
            .Select(char.ToLowerInvariant)
            .ToArray());
    }

    private static IReadOnlyDictionary<string, string> DiscoverFonts()
    {
        Dictionary<string, string> fontPaths = new(StringComparer.OrdinalIgnoreCase);

        Register(fontPaths, "Carlito-Regular", "/usr/share/fonts/google-carlito-fonts/Carlito-Regular.ttf", "C:/Windows/Fonts/calibri.ttf");
        Register(fontPaths, "Carlito-Bold", "/usr/share/fonts/google-carlito-fonts/Carlito-Bold.ttf", "C:/Windows/Fonts/calibrib.ttf");
        Register(fontPaths, "Carlito-Italic", "/usr/share/fonts/google-carlito-fonts/Carlito-Italic.ttf", "C:/Windows/Fonts/calibrii.ttf");
        Register(fontPaths, "Carlito-BoldItalic", "/usr/share/fonts/google-carlito-fonts/Carlito-BoldItalic.ttf", "C:/Windows/Fonts/calibriz.ttf");

        Register(fontPaths, "LiberationSans-Regular", "/usr/share/fonts/liberation-sans-fonts/LiberationSans-Regular.ttf", "C:/Windows/Fonts/arial.ttf");
        Register(fontPaths, "LiberationSans-Bold", "/usr/share/fonts/liberation-sans-fonts/LiberationSans-Bold.ttf", "C:/Windows/Fonts/arialbd.ttf");
        Register(fontPaths, "LiberationSans-Italic", "/usr/share/fonts/liberation-sans-fonts/LiberationSans-Italic.ttf", "C:/Windows/Fonts/ariali.ttf");
        Register(fontPaths, "LiberationSans-BoldItalic", "/usr/share/fonts/liberation-sans-fonts/LiberationSans-BoldItalic.ttf", "C:/Windows/Fonts/arialbi.ttf");

        Register(fontPaths, "Caladea-Regular", "/usr/share/fonts/google-crosextra-caladea-fonts/Caladea-Regular.ttf", "C:/Windows/Fonts/times.ttf");
        Register(fontPaths, "Caladea-Bold", "/usr/share/fonts/google-crosextra-caladea-fonts/Caladea-Bold.ttf", "C:/Windows/Fonts/timesbd.ttf");
        Register(fontPaths, "Caladea-Italic", "/usr/share/fonts/google-crosextra-caladea-fonts/Caladea-Italic.ttf", "C:/Windows/Fonts/timesi.ttf");
        Register(fontPaths, "Caladea-BoldItalic", "/usr/share/fonts/google-crosextra-caladea-fonts/Caladea-BoldItalic.ttf", "C:/Windows/Fonts/timesbi.ttf");

        Register(fontPaths, "LiberationSerif-Regular", "/usr/share/fonts/liberation-serif-fonts/LiberationSerif-Regular.ttf");
        Register(fontPaths, "LiberationSerif-Bold", "/usr/share/fonts/liberation-serif-fonts/LiberationSerif-Bold.ttf");
        Register(fontPaths, "LiberationSerif-Italic", "/usr/share/fonts/liberation-serif-fonts/LiberationSerif-Italic.ttf");
        Register(fontPaths, "LiberationSerif-BoldItalic", "/usr/share/fonts/liberation-serif-fonts/LiberationSerif-BoldItalic.ttf");

        Register(fontPaths, "LiberationMono-Regular", "/usr/share/fonts/liberation-mono-fonts/LiberationMono-Regular.ttf", "C:/Windows/Fonts/consola.ttf", "C:/Windows/Fonts/cour.ttf");
        Register(fontPaths, "LiberationMono-Bold", "/usr/share/fonts/liberation-mono-fonts/LiberationMono-Bold.ttf", "C:/Windows/Fonts/consolab.ttf", "C:/Windows/Fonts/courbd.ttf");
        Register(fontPaths, "LiberationMono-Italic", "/usr/share/fonts/liberation-mono-fonts/LiberationMono-Italic.ttf", "C:/Windows/Fonts/consolai.ttf", "C:/Windows/Fonts/couri.ttf");
        Register(fontPaths, "LiberationMono-BoldItalic", "/usr/share/fonts/liberation-mono-fonts/LiberationMono-BoldItalic.ttf", "C:/Windows/Fonts/consolaz.ttf", "C:/Windows/Fonts/courbi.ttf");

        if (fontPaths.Count == 0)
        {
            throw new InvalidOperationException("No suitable TrueType fonts were found for PDF rendering. Install Carlito/Liberation fonts or assign PdfSharp GlobalFontSettings.FontResolver before exporting.");
        }

        return fontPaths;
    }

    private static void Register(IDictionary<string, string> fontPaths, string faceName, params string[] candidates)
    {
        foreach (string candidate in candidates)
        {
            if (File.Exists(candidate))
            {
                fontPaths[faceName] = candidate;
                return;
            }
        }
    }
}
