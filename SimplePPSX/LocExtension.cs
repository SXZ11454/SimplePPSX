using System;
using System.Windows.Markup;

namespace SimplePPSX
{
	/// <summary>
	/// XAML's door into the resx store: Text="{loc:Loc ToolbarPointer}".
	///
	/// The value is resolved ONCE, when the parser builds the window - there is
	/// no live re-resolution, by design: the language is a start-up setting
	/// (see <see cref="Loc.ApplyLanguage"/>, which runs before any window is
	/// parsed), so parse time is exactly when the choice is current.
	/// </summary>
	[MarkupExtensionReturnType(typeof(string))]
	public sealed class LocExtension : MarkupExtension
	{
		/// <summary>The resx key. Defaults to the constructor argument.</summary>
		public string Key { get; set; }

		public LocExtension()
		{
		}

		public LocExtension(string key)
		{
			this.Key = key;
		}

		public override object ProvideValue(IServiceProvider serviceProvider)
		{
			if (string.IsNullOrEmpty(this.Key))
			{
				return string.Empty;
			}
			return Loc.T(this.Key);
		}
	}
}
