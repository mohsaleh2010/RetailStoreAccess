using System.Text;

namespace RetailStore.Domain.Printing;

/// <summary>The barcode of a label (modLabels, tools/barcode_reference.py): Pattern(code) = "1010..." one character per module
/// (1 = bar), no quiet zone: EAN-13 for 13 digits with a valid check digit, otherwise Code 128 (set C for digit pairs, set B for
/// the rest), "" when the text cannot be encoded (Arabic letters).</summary>
public static class Barcode
{
    /// <summary>modLabels.MAX_COPIES: labels of one product.</summary>
    public const int MaxCopies = 500;

    private static readonly string[] EanL = ["0001101", "0011001", "0010011", "0111101", "0100011", "0110001", "0101111", "0111011", "0110111", "0001011"];
    private static readonly string[] EanG = ["0100111", "0110011", "0011011", "0100001", "0011101", "0111001", "0000101", "0010001", "0001001", "0010111"];
    private static readonly string[] EanR = ["1110010", "1100110", "1101100", "1000010", "1011100", "1001110", "1010000", "1000100", "1001000", "1110100"];
    private static readonly string[] EanParity = ["LLLLLL", "LLGLGG", "LLGGLG", "LLGGGL", "LGLLGG", "LGGLLG", "LGGGLL", "LGLGLG", "LGLGGL", "LGGLGL"];

    /// <summary>Code 128 bar / space widths of the values 0..106 (106 = stop, 7 elements).</summary>
    private static readonly string[] C128 = (
        "212222 222122 222221 121223 121322 131222 122213 122312 132212 221213 " +
        "221312 231212 112232 122132 122231 113222 123122 123221 223211 221132 " +
        "221231 213212 223112 312131 311222 321122 321221 312212 322112 322211 " +
        "212123 212321 232121 111323 131123 131321 112313 132113 132311 211313 " +
        "231113 231311 112133 112331 132131 113123 113321 133121 313121 211331 " +
        "231131 213113 213311 213131 311123 311321 331121 312113 312311 332111 " +
        "314111 221411 431111 111224 111422 121124 121421 141122 141221 112214 " +
        "112412 122114 122411 142112 142211 241211 221114 413111 241112 134111 " +
        "111242 121142 121241 114212 124112 124211 411212 421112 421211 212141 " +
        "214121 412121 111143 111341 131141 114113 114311 411113 411311 113141 " +
        "114131 311141 411131 211412 211214 211232 2331112").Split(' ');

    private const int StartB = 104, StartC = 105, CodeB = 100, Stop = 106;

    /// <summary>modLabels.BarcodePattern.</summary>
    public static string Pattern(string? code)
    {
        string c = (code ?? "").Trim();
        return EanCheckOk(c) ? Ean13(c) : Code128(c);
    }

    /// <summary>modLabels.EanCheckOk: 13 digits whose last one is the check digit.</summary>
    public static bool EanCheckOk(string code)
    {
        if (code.Length != 13 || code.Any(ch => ch < '0' || ch > '9'))
        {
            return false;
        }
        int total = 0;
        for (int i = 0; i < 12; i++)
        {
            total += (code[i] - '0') * (i % 2 == 1 ? 3 : 1);
        }
        return (10 - total % 10) % 10 == code[12] - '0';
    }

    private static string Ean13(string code)
    {
        string parity = EanParity[code[0] - '0'];
        var s = new StringBuilder("101");
        for (int i = 0; i < 6; i++)
        {
            s.Append((parity[i] == 'L' ? EanL : EanG)[code[i + 1] - '0']);
        }
        s.Append("01010");
        for (int i = 7; i < 13; i++)
        {
            s.Append(EanR[code[i] - '0']);
        }
        return s.Append("101").ToString();
    }

    /// <summary>modLabels.Code128Pattern: "" for an empty text or one with a character outside printable ASCII.</summary>
    public static string Code128(string text)
    {
        if (text.Length == 0 || text.Any(ch => ch < 32 || ch > 126))
        {
            return "";
        }
        var values = new List<int>();
        if (text.All(char.IsAsciiDigit) && text.Length >= 2)
        {
            values.Add(StartC);                          // two digits per symbol
            for (int i = 0; i + 1 < text.Length; i += 2)
            {
                values.Add(int.Parse(text.AsSpan(i, 2)));
            }
            if (text.Length % 2 == 1)
            {
                values.Add(CodeB);                       // code B for the last digit
                values.Add(text[^1] - 32);
            }
        }
        else
        {
            values.Add(StartB);
            values.AddRange(text.Select(ch => ch - 32));
        }
        int check = values[0];
        for (int i = 1; i < values.Count; i++)
        {
            check += i * values[i];
        }
        values.Add(check % 103);
        values.Add(Stop);
        var s = new StringBuilder();
        foreach (int v in values)
        {
            bool bar = true;
            foreach (char w in C128[v])
            {
                s.Append(bar ? '1' : '0', w - '0');
                bar = !bar;
            }
        }
        return s.ToString();
    }

    /// <summary>modLabels.LabelCode: the product barcode when it can be encoded, otherwise the product code.</summary>
    public static string LabelCode(string? barcode, string? productCode)
    {
        string c = (barcode ?? "").Trim();
        return c.Length > 0 && Pattern(c).Length > 0 ? c : (productCode ?? "").Trim();
    }

    /// <summary>modLabels.UnitsToCopies: one label per unit; a fraction (a weight) still needs one label; 1..500.</summary>
    public static int UnitsToCopies(decimal units) => (int)Math.Clamp(Math.Ceiling(units), 1, MaxCopies);

    /// <summary>The copies typed for one product: 1..500 (LabelCopiesChanged).</summary>
    public static int Copies(int typed) => Math.Clamp(typed, 1, MaxCopies);

    /// <summary>The bars of a pattern as (start module, width in modules), for drawing.</summary>
    public static IEnumerable<(int Start, int Width)> Bars(string pattern)
    {
        int i = 0;
        while (i < pattern.Length)
        {
            if (pattern[i] != '1')
            {
                i++;
                continue;
            }
            int j = i;
            while (j + 1 < pattern.Length && pattern[j + 1] == '1')
            {
                j++;
            }
            yield return (i, j - i + 1);
            i = j + 1;
        }
    }
}

/// <summary>The kinds of a text line of a label (LabelSettings TopLine1 / TopLine2 / BottomLine1 / BottomLine2).</summary>
public static class LabelLine
{
    public const string None = "NONE", Store = "STORE", Name = "NAME", Price = "PRICE", Code = "CODE", Barcode = "BARCODE";
}

/// <summary>A text line placed on a label (millimetres from the top-left corner of the label).</summary>
public sealed record LabelTextLine(string Kind, double Top, double Height);

/// <summary>modLabels.ApplyLabelLayout + DrawBarcode in millimetres: the text lines above and below the barcode, the box of the
/// barcode, and the module width (BarWidth, made smaller so the code and a 7-module quiet zone on each side fit).</summary>
public sealed record LabelLayout(double Width, double Height, double Pad, double FontPt, IReadOnlyList<LabelTextLine> Lines,
                                 double BarLeft, double BarTop, double BarWidth, double BarHeight, double ModuleMm)
{
    private const double MmPerTwip = 1 / 56.7;
    private const double MmPerPoint = 25.4 / 72;

    public static LabelLayout For(double width, double height, double barHeight, double barModule, int fontPt,
                                  string? top1, string? top2, string? bottom1, string? bottom2)
    {
        static string K(string? s) => string.IsNullOrWhiteSpace(s) ? LabelLine.None : s;
        double pad = 1;                                                 // 1 mm inside the label
        double lineH = fontPt * 20 * 1.35 * MmPerTwip;
        var lines = new List<LabelTextLine>();
        double y = pad;
        foreach (string k in new[] { K(top1), K(top2) })
        {
            if (k != LabelLine.None)
            {
                lines.Add(new LabelTextLine(k, y, lineH));
                y += lineH;
            }
        }
        double yb = height - pad;
        if (K(bottom2) != LabelLine.None)
        {
            yb -= lineH;
            lines.Add(new LabelTextLine(K(bottom2), yb, lineH));
        }
        if (K(bottom1) != LabelLine.None)
        {
            yb -= lineH;
            lines.Add(new LabelTextLine(K(bottom1), yb, lineH));
        }
        double gap = 30 * MmPerTwip;
        double room = yb - y - 2 * gap;
        double barH = Math.Max(Math.Min(barHeight, room), 60 * MmPerTwip);
        return new LabelLayout(width, height, pad, fontPt, lines, pad, y + gap + (room - barH) / 2, width - 2 * pad, barH,
                               barModule <= 0 ? 0.25 : barModule);
    }

    /// <summary>DrawBarcode: the module width and the left edge of the bars of a pattern of n modules.</summary>
    public (double Module, double Left) Bars(int modules)
    {
        double m = ModuleMm;
        if (m * (modules + 14) > BarWidth)
        {
            m = BarWidth / (modules + 14);                              // 7-module quiet zone on each side
        }
        return (m, BarLeft + (BarWidth - m * modules) / 2);
    }

    /// <summary>The font size in millimetres (SVG text).</summary>
    public double FontMm => FontPt * MmPerPoint;
}
