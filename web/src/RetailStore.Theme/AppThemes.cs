using MudBlazor;
using RetailStore.Domain.Appearance;
using S = RetailStore.Domain.Appearance.AppearanceRules.Surfaces;
using St = RetailStore.Domain.Appearance.AppearanceRules.States;

namespace RetailStore.Theme;

/// <summary>The MudBlazor theme of docs/90 section 13: the surfaces, texts and states of both modes (3.1, 3.3), the
/// primary colour of the user (3.2), the font and sizes (4), the radius and the frame sizes (5, 6). What the theme does
/// not cover is in wwwroot/retailstore-theme.css with the same token names.</summary>
public static class AppThemes
{
    /// <summary>The font stacks (docs/90 4): both fonts carry Latin letters, so no third font.</summary>
    public static string[] FontStack(string font) =>
        font == AppearanceRules.FontCairo
            ? ["Cairo", "IBM Plex Sans Arabic", "Segoe UI", "Tahoma", "sans-serif"]
            : ["IBM Plex Sans Arabic", "Cairo", "Segoe UI", "Tahoma", "sans-serif"];

    public static MudTheme Build(string color, string font)
    {
        string[] family = FontStack(font);
        return new MudTheme
        {
            PaletteLight = new PaletteLight
            {
                Primary = AppearanceRules.PrimaryFor(color, false),
                PrimaryContrastText = AppearanceRules.OnPrimary(false),
                Secondary = S.Text2Light,
                Background = S.BgLight,
                BackgroundGray = S.Surface2Light,
                Surface = S.SurfaceLight,
                AppbarBackground = S.SurfaceLight,
                AppbarText = S.TextLight,
                DrawerBackground = S.SurfaceLight,
                DrawerText = S.TextLight,
                DrawerIcon = S.Text2Light,
                TextPrimary = S.TextLight,
                TextSecondary = S.Text2Light,
                TextDisabled = S.Text3Light,
                ActionDefault = S.Text2Light,
                LinesDefault = S.BorderLight,
                LinesInputs = S.BorderStrongLight,
                TableLines = S.BorderLight,
                TableHover = S.Surface2Light,
                TableStriped = S.Surface2Light,
                Divider = S.BorderLight,
                Success = St.SuccessLight,
                Warning = St.WarningLight,
                Error = St.ErrorLight,
                Info = St.InfoLight,
            },
            PaletteDark = new PaletteDark
            {
                Primary = AppearanceRules.PrimaryFor(color, true),
                PrimaryContrastText = AppearanceRules.OnPrimary(true),
                Secondary = S.Text2Dark,
                Background = S.BgDark,
                BackgroundGray = S.Surface2Dark,
                Surface = S.SurfaceDark,
                AppbarBackground = S.SurfaceDark,
                AppbarText = S.TextDark,
                DrawerBackground = S.SurfaceDark,
                DrawerText = S.TextDark,
                DrawerIcon = S.Text2Dark,
                TextPrimary = S.TextDark,
                TextSecondary = S.Text2Dark,
                TextDisabled = S.Text3Dark,
                ActionDefault = S.Text2Dark,
                LinesDefault = S.BorderDark,
                LinesInputs = S.BorderStrongDark,
                TableLines = S.BorderDark,
                TableHover = S.Surface2Dark,
                TableStriped = S.Surface2Dark,
                Divider = S.BorderDark,
                Success = St.SuccessDark,
                Warning = St.WarningDark,
                Error = St.ErrorDark,
                Info = St.InfoDark,
                SuccessContrastText = S.OnPrimaryDark,
                WarningContrastText = S.OnPrimaryDark,
                ErrorContrastText = S.OnPrimaryDark,
                InfoContrastText = S.OnPrimaryDark,
            },
            Typography = new Typography
            {
                Default = new DefaultTypography { FontFamily = family, FontSize = "0.875rem", FontWeight = "400", LineHeight = "1.6" },
                Body1 = new Body1Typography { FontFamily = family, FontSize = "0.875rem", FontWeight = "400", LineHeight = "1.6" },
                Body2 = new Body2Typography { FontFamily = family, FontSize = "0.8125rem", FontWeight = "500", LineHeight = "1.6" },
                Caption = new CaptionTypography { FontFamily = family, FontSize = "0.75rem", FontWeight = "400", LineHeight = "1.5" },
                Button = new ButtonTypography { FontFamily = family, FontSize = "0.875rem", FontWeight = "600", TextTransform = "none" },
                H4 = new H4Typography { FontFamily = family, FontSize = "1.75rem", FontWeight = "700", LineHeight = "1.3" },
                H5 = new H5Typography { FontFamily = family, FontSize = "1.375rem", FontWeight = "700", LineHeight = "1.4" },
                H6 = new H6Typography { FontFamily = family, FontSize = "1rem", FontWeight = "600", LineHeight = "1.5" },
                Subtitle1 = new Subtitle1Typography { FontFamily = family, FontSize = "0.875rem", FontWeight = "600" },
                Subtitle2 = new Subtitle2Typography { FontFamily = family, FontSize = "0.8125rem", FontWeight = "600" },
                Overline = new OverlineTypography { FontFamily = family, FontSize = "0.75rem", FontWeight = "600", TextTransform = "none" },
            },
            LayoutProperties = new LayoutProperties
            {
                DefaultBorderRadius = "6px",
                DrawerWidthLeft = "264px",
                DrawerWidthRight = "264px",
                DrawerMiniWidthLeft = "64px",
                DrawerMiniWidthRight = "64px",
                AppbarHeight = "56px",
            },
        };
    }
}
