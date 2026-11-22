using System;
using System.Windows;
using System.Windows.Media;
using Microsoft.Win32;

namespace SimplePPSX
{
	/// <summary>
	/// The light / dark brush set for every piece of chrome, and the plumbing
	/// that chooses between them.
	///
	/// Two resource groups live here:
	///
	///   - the ten Toolbar*Brush keys the toolbar and the thumbnail panel bind
	///     to (Style_\ToolbarStyle.xaml used to declare them once, in the light
	///     colours), and
	///   - the theme-key compat layer from Style_\SquareCorners.xaml: the
	///     Button* / ContextMenu* / ToolTip* / Page* / ScrollBar* / System*
	///     keys the removed ModernWpfUI used to serve out of its theme
	///     dictionaries. The names were kept so no consumer had to change;
	///     what changes is where the value comes from.
	///
	/// Both groups are stamped from here: two parallel colour tables, and
	/// <see cref="Apply"/> writes the pair for the actual theme into the
	/// application resources under the same keys.
	///
	/// Why from code and not from XAML theme dictionaries: WPF dictionaries
	/// have no Light / Dark variants of their own. WPF theme switching would
	/// mean shipping duplicate dictionaries and re-merging them; stamping
	/// updates in place reaches every consumer, because they already resolve
	/// with DynamicResource.
	///
	/// When it runs: once at start-up (App.OnStartup, together with the
	/// MahApps theme switch) and again whenever the settings page changes the
	/// mode. The windows no longer watch for a live system switch - the
	/// follow-the-system mode is re-read at start-up and whenever the user
	/// lands on the page, not while it is open; that live path was
	/// ModernWpf's ActualTheme event, and the hook went away with the library.
	///
	/// The mode itself (system / light / dark) is the settings page's
	/// ThemeComboBox, stored through the usual chain - see ViewHelper.ThemeMode.
	/// </summary>
	internal static class ToolbarTheme
	{
		/// <summary>The three modes, as the settings page stores them.</summary>
		internal const string ModeSystem = "system";
		internal const string ModeLight = "light";
		internal const string ModeDark = "dark";

		/// <summary>The accent pair in the MahApps theme name - the settings
		/// window's controls read it. Cobalt is the nearest bundled accent to
		/// the toolbar's #0078D4 family.</summary>
		private const string MahAppsAccent = "Cobalt";

		private static readonly string[] Keys =
		{
			// ---- toolbar chrome ----
			"ToolbarBackgroundBrush",
			"ToolbarBorderBrush",
			"ToolbarDividerBrush",
			"ToolbarForegroundBrush",
			"ToolbarFillSelectedBrush",
			"ToolbarForegroundSelectedBrush",
			"ToolbarAccentOutlineBrush",
			"ToolbarFillHoverBrush",
			"ToolbarFillPressedBrush",
			"ToolbarTrackPlateBrush",
			// ---- compat layer (formerly ModernWpf theme keys) ----
			"ButtonBackground",
			"ButtonBackgroundPointerOver",
			"ButtonBackgroundPressed",
			"ButtonBackgroundDisabled",
			"ButtonBorderBrush",
			"ButtonBorderBrushPointerOver",
			"ButtonBorderBrushPressed",
			"ButtonBorderBrushDisabled",
			"ButtonForeground",
			"ButtonForegroundPointerOver",
			"ButtonForegroundPressed",
			"ButtonForegroundDisabled",
			"CheckBoxBackground",
			"CheckBoxBorderBrush",
			"ContextMenuBackground",
			"ContextMenuBorderBrush",
			"ContextMenuForeground",
			"FlyoutBackground",
			"FlyoutBorderBrush",
			"MenuBarItemBackgroundSelected",
			"MenuBarItemBorderBrush",
			"MenuFlyoutSubItemChevron",
			"PageBackground",
			"PageForeground",
			"ApplicationPageBackgroundThemeBrush",
			"ScrollBarButtonArrowForeground",
			"ScrollBarButtonBackground",
			"ScrollBarThumbFill",
			"ScrollBarTrackFill",
			"ScrollBarTrackFillPointerOver",
			"ScrollBarTrackStroke",
			"SystemControlBackgroundListLowBrush",
			"SystemControlForegroundBaseHighBrush",
			"SystemControlHighlightAccentBrush",
			"TextFillColorDisabled",
			"TextFillColorDisabledBrush",
			"ToolTipBackground",
			"ToolTipBorderBrush",
			"ToolTipForeground"
		};

		// Light: the old design, kept value for value - white plate, #666 outline
		// and hairlines, #3F3F3F ink, the pale track for the eraser slider. The
		// accent pair is #0078D4, the hover and pressed washes are black-alpha.
		private static readonly Color[] Light =
		{
			Color.FromRgb(0xFF, 0xFF, 0xFF), // ToolbarBackgroundBrush
			Color.FromRgb(0x66, 0x66, 0x66), // ToolbarBorderBrush
			Color.FromRgb(0x66, 0x66, 0x66), // ToolbarDividerBrush
			Color.FromRgb(0x3F, 0x3F, 0x3F), // ToolbarForegroundBrush
			Color.FromRgb(0x00, 0x78, 0xD4), // ToolbarFillSelectedBrush
			Color.FromRgb(0xFF, 0xFF, 0xFF), // ToolbarForegroundSelectedBrush
			Color.FromRgb(0x00, 0x78, 0xD4), // ToolbarAccentOutlineBrush
			Color.FromArgb(0x1A, 0x00, 0x00, 0x00), // ToolbarFillHoverBrush
			Color.FromArgb(0x26, 0x00, 0x00, 0x00), // ToolbarFillPressedBrush
			Color.FromRgb(0xEC, 0xEC, 0xEC), // ToolbarTrackPlateBrush
			// ---- compat layer, light ----
			Color.FromArgb(0x14, 0x00, 0x00, 0x00), // ButtonBackground - 8% ink wash
			Color.FromArgb(0x1F, 0x00, 0x00, 0x00), // ButtonBackgroundPointerOver - 12%
			Color.FromArgb(0x29, 0x00, 0x00, 0x00), // ButtonBackgroundPressed - 16%
			Color.FromArgb(0x0F, 0x00, 0x00, 0x00), // ButtonBackgroundDisabled - 6%
			Color.FromArgb(0x33, 0x00, 0x00, 0x00), // ButtonBorderBrush - 20% hairline
			Color.FromRgb(0x7A, 0x7A, 0x7A), // ButtonBorderBrushPointerOver
			Color.FromArgb(0x46, 0x00, 0x00, 0x00), // ButtonBorderBrushPressed
			Color.FromArgb(0x1A, 0x00, 0x00, 0x00), // ButtonBorderBrushDisabled
			Color.FromRgb(0x1A, 0x1A, 0x1A), // ButtonForeground - near-black ink
			Color.FromRgb(0x00, 0x00, 0x00), // ButtonForegroundPointerOver - full ink
			Color.FromRgb(0x33, 0x33, 0x33), // ButtonForegroundPressed
			Color.FromArgb(0x61, 0x00, 0x00, 0x00), // ButtonForegroundDisabled - 38%
			Color.FromArgb(0x14, 0x00, 0x00, 0x00), // CheckBoxBackground
			Color.FromArgb(0x33, 0x00, 0x00, 0x00), // CheckBoxBorderBrush
			Color.FromRgb(0xF5, 0xF5, 0xF5), // ContextMenuBackground
			Color.FromRgb(0x66, 0x66, 0x66), // ContextMenuBorderBrush
			Color.FromRgb(0x1A, 0x1A, 0x1A), // ContextMenuForeground
			Color.FromRgb(0xF5, 0xF5, 0xF5), // FlyoutBackground
			Color.FromRgb(0x66, 0x66, 0x66), // FlyoutBorderBrush
			Color.FromArgb(0x14, 0x00, 0x00, 0x00), // MenuBarItemBackgroundSelected
			Color.FromArgb(0x33, 0x00, 0x00, 0x00), // MenuBarItemBorderBrush
			Color.FromRgb(0x1A, 0x1A, 0x1A), // MenuFlyoutSubItemChevron
			Color.FromRgb(0xF3, 0xF3, 0xF3), // PageBackground - the Win10 settings grey
			Color.FromRgb(0x1A, 0x1A, 0x1A), // PageForeground
			Color.FromRgb(0xF3, 0xF3, 0xF3), // ApplicationPageBackgroundThemeBrush
			Color.FromRgb(0x61, 0x61, 0x61), // ScrollBarButtonArrowForeground
			Color.FromArgb(0x01, 0x00, 0x00, 0x00), // ScrollBarButtonBackground - click catch
			Color.FromArgb(0x66, 0x00, 0x00, 0x00), // ScrollBarThumbFill
			Color.FromArgb(0x0F, 0x00, 0x00, 0x00), // ScrollBarTrackFill
			Color.FromArgb(0x14, 0x00, 0x00, 0x00), // ScrollBarTrackFillPointerOver
			Color.FromArgb(0x29, 0x00, 0x00, 0x00), // ScrollBarTrackStroke
			Color.FromArgb(0x0F, 0x00, 0x00, 0x00), // SystemControlBackgroundListLowBrush
			Color.FromRgb(0x1A, 0x1A, 0x1A), // SystemControlForegroundBaseHighBrush
			Color.FromRgb(0x00, 0x78, 0xD4), // SystemControlHighlightAccentBrush
			Color.FromArgb(0x61, 0x00, 0x00, 0x00), // TextFillColorDisabled (Color)
			Color.FromArgb(0x61, 0x00, 0x00, 0x00), // TextFillColorDisabledBrush
			Color.FromRgb(0xF5, 0xF5, 0xF5), // ToolTipBackground
			Color.FromRgb(0x66, 0x66, 0x66), // ToolTipBorderBrush
			Color.FromRgb(0x1A, 0x1A, 0x1A) // ToolTipForeground
		};

		// Dark: a #2B plate under the same toolbar opacity, with the ink, the
		// outline and the washes turned around it - light ink on the dark plate,
		// white-alpha for hover and pressed, a #3B track. The accent pair stays
		// the light set's: #0078D4 reads on the dark plate exactly as it does on
		// white, and the selected glyph is white in both.
		private static readonly Color[] Dark =
		{
			Color.FromRgb(0x2B, 0x2B, 0x2B), // ToolbarBackgroundBrush
			Color.FromRgb(0x9B, 0x9B, 0x9B), // ToolbarBorderBrush
			Color.FromRgb(0x9B, 0x9B, 0x9B), // ToolbarDividerBrush
			Color.FromRgb(0xEC, 0xEC, 0xEC), // ToolbarForegroundBrush
			Color.FromRgb(0x00, 0x78, 0xD4), // ToolbarFillSelectedBrush
			Color.FromRgb(0xFF, 0xFF, 0xFF), // ToolbarForegroundSelectedBrush
			Color.FromRgb(0x00, 0x78, 0xD4), // ToolbarAccentOutlineBrush
			Color.FromArgb(0x1A, 0xFF, 0xFF, 0xFF), // ToolbarFillHoverBrush
			Color.FromArgb(0x26, 0xFF, 0xFF, 0xFF), // ToolbarFillPressedBrush
			Color.FromRgb(0x3B, 0x3B, 0x3B), // ToolbarTrackPlateBrush
			// ---- compat layer, dark ----
			Color.FromArgb(0x14, 0xFF, 0xFF, 0xFF), // ButtonBackground - 8% white wash
			Color.FromArgb(0x1F, 0xFF, 0xFF, 0xFF), // ButtonBackgroundPointerOver
			Color.FromArgb(0x29, 0xFF, 0xFF, 0xFF), // ButtonBackgroundPressed
			Color.FromArgb(0x0F, 0xFF, 0xFF, 0xFF), // ButtonBackgroundDisabled
			Color.FromArgb(0x33, 0xFF, 0xFF, 0xFF), // ButtonBorderBrush
			Color.FromArgb(0xFF, 0xB0, 0xB0, 0xB0), // ButtonBorderBrushPointerOver
			Color.FromArgb(0x46, 0xFF, 0xFF, 0xFF), // ButtonBorderBrushPressed
			Color.FromArgb(0x1A, 0xFF, 0xFF, 0xFF), // ButtonBorderBrushDisabled
			Color.FromRgb(0xEC, 0xEC, 0xEC), // ButtonForeground - near-white ink
			Color.FromRgb(0xFF, 0xFF, 0xFF), // ButtonForegroundPointerOver
			Color.FromRgb(0xD9, 0xD9, 0xD9), // ButtonForegroundPressed
			Color.FromArgb(0x61, 0xF0, 0xF0, 0xF0), // ButtonForegroundDisabled
			Color.FromArgb(0x14, 0xFF, 0xFF, 0xFF), // CheckBoxBackground
			Color.FromArgb(0x33, 0xFF, 0xFF, 0xFF), // CheckBoxBorderBrush
			Color.FromRgb(0x2B, 0x2B, 0x2B), // ContextMenuBackground
			Color.FromRgb(0x9B, 0x9B, 0x9B), // ContextMenuBorderBrush
			Color.FromRgb(0xEC, 0xEC, 0xEC), // ContextMenuForeground
			Color.FromRgb(0x2B, 0x2B, 0x2B), // FlyoutBackground
			Color.FromRgb(0x9B, 0x9B, 0x9B), // FlyoutBorderBrush
			Color.FromArgb(0x14, 0xFF, 0xFF, 0xFF), // MenuBarItemBackgroundSelected
			Color.FromArgb(0x33, 0xFF, 0xFF, 0xFF), // MenuBarItemBorderBrush
			Color.FromRgb(0xEC, 0xEC, 0xEC), // MenuFlyoutSubItemChevron
			Color.FromRgb(0x26, 0x26, 0x26), // PageBackground
			Color.FromRgb(0xF1, 0xF1, 0xF1), // PageForeground
			Color.FromRgb(0x26, 0x26, 0x26), // ApplicationPageBackgroundThemeBrush
			Color.FromArgb(0x9E, 0xF0, 0xF0, 0xF0), // ScrollBarButtonArrowForeground
			Color.FromArgb(0x01, 0xFF, 0xFF, 0xFF), // ScrollBarButtonBackground
			Color.FromArgb(0x66, 0xFF, 0xFF, 0xFF), // ScrollBarThumbFill
			Color.FromArgb(0x0F, 0xFF, 0xFF, 0xFF), // ScrollBarTrackFill
			Color.FromArgb(0x14, 0xFF, 0xFF, 0xFF), // ScrollBarTrackFillPointerOver
			Color.FromArgb(0x29, 0xFF, 0xFF, 0xFF), // ScrollBarTrackStroke
			Color.FromArgb(0x0F, 0xFF, 0xFF, 0xFF), // SystemControlBackgroundListLowBrush
			Color.FromRgb(0xF1, 0xF1, 0xF1), // SystemControlForegroundBaseHighBrush
			Color.FromRgb(0x00, 0x78, 0xD4), // SystemControlHighlightAccentBrush
			Color.FromArgb(0x61, 0xF0, 0xF0, 0xF0), // TextFillColorDisabled (Color)
			Color.FromArgb(0x61, 0xF0, 0xF0, 0xF0), // TextFillColorDisabledBrush
			Color.FromRgb(0x2B, 0x2B, 0x2B), // ToolTipBackground
			Color.FromRgb(0x9B, 0x9B, 0x9B), // ToolTipBorderBrush
			Color.FromRgb(0xEC, 0xEC, 0xEC) // ToolTipForeground
		};

		/// <summary>
		/// Writes the brush pair for the current theme into the application
		/// resources, under the same keys the dictionaries declared. Harmless to
		/// call twice - the second write is the same values.
		/// </summary>
		internal static void Apply()
		{
			if (Application.Current == null)
			{
				return;
			}

			ResourceDictionary resources = Application.Current.Resources;
			ToolbarTheme.StampPalette(resources, ToolbarTheme.IsDark() ? Dark : Light);
		}

		/// <summary>Same job as <see cref="Apply"/>, for a caller that already
		/// knows which side it wants.</summary>
		private static void StampPalette(ResourceDictionary resources, Color[] palette)
		{
			for (int i = 0; i < ToolbarTheme.Keys.Length; i++)
			{
				// "TextFillColorDisabled" is read as a COLOR (a template builds
				// its own SolidColorBrush over it), so the dictionary entry is
				// the boxed colour itself, not a brush saying the same thing.
				if (ToolbarTheme.Keys[i] == "TextFillColorDisabled")
				{
					resources[ToolbarTheme.Keys[i]] = palette[i];
					continue;
				}
				// Frozen brushes: freezables stamped into application
				// resources get read on every frame, and a frozen brush is
				// cheaper and thread-safe. Freeze() must be called before
				// use - a Frozen (read-only) check exists, but no write one.
				SolidColorBrush brush = new SolidColorBrush(palette[i]);
				brush.Freeze();
				resources[ToolbarTheme.Keys[i]] = brush;
			}
		}

		/// <summary>
		/// Maps the stored mode onto the library theme name and switches the
		/// application's theme to match: "Light.Cobalt" / "Dark.Cobalt", with
		/// "system" following whatever Windows has set. Brush stamping is this
		/// class's own job (Apply); only the library's controls read the theme.
		///
		/// The theming engine moved to ControlzEx in the MahApps 2 line - the
		/// ThemeManager lives there, not under MahApps.Metro. The bool is the
		/// high-contrast override, which this app does not do.
		/// </summary>
		internal static void SwitchMahAppsTheme()
		{
			if (Application.Current == null)
			{
				return;
			}
			string theme = (ToolbarTheme.IsDark() ? "Dark" : "Light") + "." + ToolbarTheme.MahAppsAccent;
			ControlzEx.Theming.ThemeManager.Current.ChangeTheme(Application.Current, theme, false);
		}

		/// <summary>
		/// The resolved colour side, from the stored mode. "system" asks Windows
		/// directly - the same AppsUseLightTheme value the MahApps theme switch
		/// follows - and re-reading it on every Apply keeps the brush set in step
		/// with whatever the mode says at that moment.
		/// </summary>
		private static bool IsDark()
		{
			string mode = ViewHelper.ThemeMode;
			if (mode == ToolbarTheme.ModeDark)
			{
				return true;
			}
			if (mode == ToolbarTheme.ModeLight)
			{
				return false;
			}

			// system: whatever Windows has the app theme set to. The value is 1
			// for light and 0 for dark; a missing key is a Windows too old to
			// have the setting, which only ever was light.
			try
			{
				using (RegistryKey key = Registry.CurrentUser.OpenSubKey("Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize"))
				{
					object value = key != null ? key.GetValue("AppsUseLightTheme") : null;
					if (value is int)
					{
						return (int)value == 0;
					}
				}
			}
			catch (Exception)
			{
				// A registry read is best effort; fall through to the default.
			}

			return false;
		}
	}
}
