using RetailStore.Data.DataScreens;
using RetailStore.UI.Services;

namespace RetailStore.UI.Components;

/// <summary>The titles of a data screen record (dialog and page): a new one = the NewTitle of the spec ("منتج جديد"),
/// one being edited = "تعديل" + the noun + its name ("Edit product: 100 - Pen" in English). A spec without a noun falls back to
/// "إضافة جديد" / "تعديل" + the caption of the screen.</summary>
public static class DataScreenTitles
{
    /// <summary>The message of a record page whose key is not in the table.</summary>
    public const string NotFound = "السجل غير موجود";

    public static string Of<T>(ScreenSpec<T> spec, T record, bool isNew, UiLanguage l) where T : class, new()
    {
        if (isNew)
        {
            return spec.NewTitle.Length > 0 ? l.T(spec.NewTitle) : l.T("إضافة جديد") + ": " + l.T(spec.Caption);
        }
        string noun = spec.RecordNoun.Length > 0 ? l.T(spec.RecordNoun) : l.T(spec.Caption);
        string name = Name(spec, record);
        return l.T("تعديل") + " " + noun + (name.Length > 0 ? ": " + name : "");
    }

    /// <summary>The name of a record: the text values of the first two list columns (code - name).</summary>
    public static string Name<T>(ScreenSpec<T> spec, T record) where T : class, new()
    {
        var parts = spec.Columns.Take(2)
            .Select(c => spec.Field(c.Field))
            .Where(f => f is not null && f.Kind == FieldKind.Text)
            .Select(f => f!.Get(record)?.ToString() ?? "")
            .Where(v => v.Length > 0);
        return string.Join(" - ", parts);
    }
}
