using System;
using System.Globalization;
using System.Resources;
using System.Threading;
using SimplePPSX.Properties;

namespace SimplePPSX
{
	/// <summary>
	/// The localization accessor. Every user-visible string in the UI is looked
	/// up here (from code) or through <see cref="LocExtension"/> (from XAML);
	/// nothing reads the generated designer's per-key properties, so adding a
	/// string is a resx edit only.
	///
	/// Where the strings live:
	///   - Properties\Resources.resx       the NEUTRAL set, Simplified Chinese;
	///   - Properties\ResourcesEnglish.resx the English set, embedded into the
	///     main assembly under the manifest name
	///     SimplePPSX.Properties.Resources.en (csproj: LogicalName) and probed
	///     directly by this class.
	///
	/// The choice comes from the settings page's language combo and travels the
	/// usual ConfigController - ConfigHelper - ViewHelper chain; "system" leaves
	/// the thread cultures alone, which is what following the OS means.
	/// </summary>
	internal static class Loc
	{
		internal const string ModeSystem = "system";
		internal const string ModeChinese = "zh";
		internal const string ModeEnglish = "en";

		/// <summary>The neutral (Simplified Chinese) set, via the generated
		/// designer's standard manager. Never used for a direct "en" probe.</summary>
		private static readonly ResourceManager _neutral = Resources.ResourceManager;

		/// <summary>The English set, embedded into the MAIN assembly under the
		/// exact stream name a culture probe would use. It is read through its
		/// own ResourceManager (base name "...Resources.en") instead of the
		/// neutral one, because a ResourceManager never looks into the primary
		/// assembly for a non-neutral culture - it would go hunting for a
		/// satellite .resources.dll that this single-exe app does not ship.</summary>
		private static readonly ResourceManager _english =
			new ResourceManager("SimplePPSX.Properties.Resources.en", typeof(Loc).Assembly);

		/// <summary>Whether the current UI culture is English - i.e. whether
		/// the English set is the one to read first.</summary>
		private static bool IsEnglishUiCulture
		{
			get
			{
				CultureInfo ui = CultureInfo.CurrentUICulture;
				return ui.Name == "en" || ui.Name.StartsWith("en-", StringComparison.OrdinalIgnoreCase);
			}
		}

		/// <summary>Looks a string up in the resx store. With an English UI
		/// culture the English set is probed first and a missing key falls back
		/// to the neutral (Chinese) file; any other culture reads the neutral
		/// file directly, so the app is shipped speaking Chinese, not
		/// machine-English, to languages it has no translation for. A missing
		/// key returns the key itself, so a forgotten translation degrades to a
		/// visible key name instead of nothing.</summary>
		internal static string T(string key)
		{
			try
			{
				if (Loc.IsEnglishUiCulture)
				{
					string english = _english.GetString(key);
					if (!string.IsNullOrEmpty(english))
					{
						return english;
					}
				}
				string value = _neutral.GetString(key);
				return string.IsNullOrEmpty(value) ? key : value;
			}
			catch (Exception)
			{
				// A broken resource store must not take the UI down. The key is
				// ugly but honest.
				return key;
			}
		}

		/// <summary>The same lookup with one format argument, for the strings
		/// that carry a number ("the logs take up {0} MB").</summary>
		internal static string T(string key, object arg)
		{
			return string.Format(CultureInfo.CurrentUICulture, Loc.T(key), arg);
		}

		/// <summary>Applies the stored language choice to the thread's UI
		/// culture. Called once at start-up, before any window exists, because
		/// XAML resolves {loc:Loc} at parse time. Changing the language at
		/// runtime is saved immediately but takes effect on the next launch -
		/// WPF strings that were resolved already stay resolved.</summary>
		internal static void ApplyLanguage(string mode)
		{
			if (mode == Loc.ModeEnglish)
			{
				CultureInfo english = new CultureInfo("en");
				CultureInfo.DefaultThreadCurrentUICulture = english;
				Thread.CurrentThread.CurrentUICulture = english;
				return;
			}
			if (mode == Loc.ModeChinese)
			{
				// Any Chinese culture probes its way down to the neutral
				// (Chinese) file; zh-CN is the ordinary choice.
				CultureInfo chinese = new CultureInfo("zh-CN");
				CultureInfo.DefaultThreadCurrentUICulture = chinese;
				Thread.CurrentThread.CurrentUICulture = chinese;
				return;
			}
			// "system" (and anything unknown): the thread culture is the OS
			// value already - leave it alone. An English OS lands in the "en"
			// set, anything else in the neutral one.
		}
	}
}
