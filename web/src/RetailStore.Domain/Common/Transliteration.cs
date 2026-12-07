using System.Text;

namespace RetailStore.Domain.Common;

/// <summary>modEnglishNames.Transliterate in C# (docs/42, web docs/107): the English name suggested for an Arabic name, for the user
/// to review on the English names page. Common words and first names / cities take their usual spelling (Words), any other word is
/// written letter by letter (Letters). The tables are generated from tools/translit.py, the Python mirror (EnglishNames.g.cs).</summary>
public static partial class Transliteration
{
    private const string Al = "\u0627\u0644";                    // the article al-
    private const string Abd = "\u0639\u0628\u062F";           // abd (Abdul...)

    private static bool IsLetter(char ch) => Letters.ContainsKey(ch.ToString());

    /// <summary>A name with the words of a business, a first name and a city -> "Establishment Al-Nor Trading".</summary>
    public static string Suggest(string? text)
    {
        var output = new StringBuilder();
        var word = new StringBuilder();
        foreach (char c in text ?? "")
        {
            char ch = c;
            if ((ch >= '\u064B' && ch <= '\u0652') || ch == '\u0640')
            {
                continue;                                               // diacritics and tatweel
            }
            if (ch >= '\u0660' && ch <= '\u0669')
            {
                ch = (char)(ch - 0x0660 + '0');                         // Arabic digits
            }
            else if (ch is '\u060C' or '\u061B')
            {
                ch = ',';
            }
            else if (ch == '\u061F')
            {
                ch = '?';
            }
            if (IsLetter(ch))
            {
                word.Append(ch);
                continue;
            }
            if (word.Length > 0)
            {
                output.Append(WordEn(word.ToString()));
                word.Clear();
            }
            output.Append(ch);
        }
        if (word.Length > 0)
        {
            output.Append(WordEn(word.ToString()));
        }
        string s = output.ToString();
        while (s.Contains("  ", StringComparison.Ordinal))
        {
            s = s.Replace("  ", " ", StringComparison.Ordinal);
        }
        return s.Trim(' ');
    }

    private static string Capital(string word) => word.Length == 0 ? word : char.ToUpperInvariant(word[0]) + word[1..];

    private static string LettersEn(string word)
    {
        var sb = new StringBuilder();
        for (int i = 0; i < word.Length; i++)
        {
            string ch = word[i].ToString();
            sb.Append(i == 0 && FirstLetters.TryGetValue(ch, out var first) ? first : Letters[ch]);
        }
        string s = sb.ToString();
        while (s.Contains("aa", StringComparison.Ordinal))
        {
            s = s.Replace("aa", "a", StringComparison.Ordinal);
        }
        return s;
    }

    private static string WordEn(string word)
    {
        if (Words.TryGetValue(word, out var known))
        {
            return known;
        }
        if (word.Length > 3 && word.StartsWith(Al, StringComparison.Ordinal))
        {
            string rest = word[2..];
            return "Al-" + (Words.TryGetValue(rest, out var w) ? w : Capital(LettersEn(rest)));
        }
        if (word.Length > 3 && word.StartsWith(Abd, StringComparison.Ordinal))
        {
            string rest = word[3..];
            if (rest.Length > 2 && rest.StartsWith(Al, StringComparison.Ordinal))
            {
                rest = rest[2..];
            }
            return "Abdul" + LettersEn(rest);
        }
        return Capital(LettersEn(word));
    }
}
