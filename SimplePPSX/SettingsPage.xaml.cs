using System;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using MahApps.Metro.Controls;

namespace SimplePPSX
{
	/// <summary>
	/// The settings page, hosted by <see cref="SettingsWindow"/>.
	///
	/// Every control applies and saves its change immediately, so there is no
	/// OK / Cancel:
	///   - start with Windows, preload window: registry / static switch,
	///   - toolbar opacity: changes <see cref="ToolbarAppearance.Opacity"/>, which
	///     reaches every backdrop.
	///
	/// The toolbar positions and the presentation simulation window were removed:
	/// the three toolbars are always pinned to the bottom edge of the presentation
	/// area now, so there was nothing left to configure.
	/// </summary>
	public partial class SettingsPage : UserControl
	{
		/// <summary>The owning window, used for the close button and the hint dialog.</summary>
		private SettingsWindow _owner;

		/// <summary>Set while the controls are being filled, so restoring the saved
		/// values is not mistaken for the user changing something.</summary>
		private bool _loading = true;

		public SettingsPage()
		{
			this.InitializeComponent();
			this.DataContext = this;

			this.LoadValues();
			this.HookComboBoxDropdowns();

			this._loading = false;
		}

		/// <summary>Called by the window once it exists, so the page can reach it.</summary>
		internal void Attach(SettingsWindow owner)
		{
			this._owner = owner;
		}

		// ================= dropdowns: touch-proofing =================

		/// <summary>
		/// Hooks every ComboBox on the page so its dropdown behaves on a touch
		/// screen. Two faults were reported with these dropdowns, and both trace
		/// back to how a WPF ComboBox holds the MOUSE for as long as its dropdown
		/// stands - the dropdown is a separate Popup window, and the box keeps a
		/// subtree-wide mouse capture over it:
		///
		///   - Touching OUTSIDE the open dropdown (or touch-dragging inside it)
		///     closes it, but on a stylus device that close can race the input
		///     promotion and leave the capture held by a popup that no longer
		///     exists. Every later press is then swallowed by a capture nothing
		///     owns: the whole window reads as frozen - "the dropdown vanished and
		///     nothing else can be clicked" - until the app is restarted.
		///   - The list inside the dropdown had no touch panning of its own, so a
		///     drag meant to scroll it was promoted into mouse events instead -
		///     which is also how a scroll turned into a selection and a close.
		///
		/// So each box gets two hooks. On open, the popup's ScrollViewer is given
		/// a PanningMode, and touch drags scroll the list as touches rather than
		/// as mouse. On close, one Background-priority pass releases any mouse
		/// capture still standing, so the window can never stay seized by a
		/// capture whose owner is gone.
		/// </summary>
		private void HookComboBoxDropdowns()
		{
			ComboBox[] boxes =
			{
				this.ThumbnailExportComboBox,
				this.ThemeComboBox,
				this.LanguageComboBox,
				this.LogCleanComboBox
			};
			foreach (ComboBox box in boxes)
			{
				box.DropDownOpened += this.ComboBox_DropDownOpened;
				box.DropDownClosed += this.ComboBox_DropDownClosed;
			}
		}

		private void ComboBox_DropDownOpened(object sender, EventArgs e)
		{
			ComboBox box = sender as ComboBox;
			if (box == null)
			{
				return;
			}

			// The popup part is named PART_Popup in the ComboBox template. Its
			// CONTENT lives in a visual tree of its own (a popup is its own
			// window), so the ScrollViewer is looked up from the popup's child,
			// and the lookup is redone on every open - the popup's tree only
			// exists while the dropdown is up.
			object popup = null;
			if (box.Template != null)
			{
				popup = box.Template.FindName("PART_Popup", box);
			}
			System.Windows.Controls.Primitives.Popup named = popup as System.Windows.Controls.Primitives.Popup;
			DependencyObject popupRoot = named != null ? named.Child : (popup as DependencyObject);
			if (popupRoot == null)
			{
				return;
			}

			ScrollViewer viewer = popupRoot as ScrollViewer ?? FindDescendant<ScrollViewer>(popupRoot);
			if (viewer != null)
			{
				// VerticalOnly: a list scrolls up and down, and a horizontal
				// component in the gesture must not be eaten by the pan.
				viewer.PanningMode = PanningMode.VerticalOnly;
			}
		}

		private void ComboBox_DropDownClosed(object sender, EventArgs e)
		{
			ComboBox box = sender as ComboBox;
			if (box == null)
			{
				return;
			}

			// At Background priority: after WPF's own close bookkeeping has run,
			// so this only ever mops up what the close left behind. The guard
			// keeps an intentional re-open (a fast second tap) from having its
			// capture torn away.
			box.Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(delegate
			{
				if (!box.IsDropDownOpen && Mouse.Captured != null)
				{
					Mouse.Capture(null);
				}
			}));
		}

		/// <summary>First descendant of the given type in the visual tree, depth first.</summary>
		private static T FindDescendant<T>(DependencyObject root) where T : DependencyObject
		{
			int count = VisualTreeHelper.GetChildrenCount(root);
			for (int i = 0; i < count; i++)
			{
				DependencyObject child = VisualTreeHelper.GetChild(root, i);
				T match = child as T ?? FindDescendant<T>(child);
				if (match != null)
				{
					return match;
				}
			}
			return null;
		}

		// ================= load =================

		private void LoadValues()
		{
			this.AutoStartSwitch.IsOn = TrayIconService.IsAutoStartEnabled();
			this.PreloadSwitch.IsOn = ViewHelper.IsPreloadEnabled;
			this.PrefetchSwitch.IsOn = ViewHelper.IsPrefetchEnabled;
			this.SelectTheme(ViewHelper.ThemeMode);
			this.SelectLanguage(ViewHelper.LanguageMode);
			this.SelectThumbnailExportHeight(ViewHelper.ThumbnailExportHeight);
			this.LogSwitch.IsOn = ViewHelper.IsLogEnabled;
			this.SelectLogAutoCleanThreshold(ViewHelper.LogAutoCleanThreshold);
			this.RefreshLogSizeText();
			this.SidebarsIdleSecondsBox.Value = ViewHelper.SidebarsIdleSeconds;
			this.SidebarsIdleOpacityBox.Value = ViewHelper.SidebarsIdleOpacityPercent;
			this.PanelExpandPercentBox.Value = ViewHelper.PanelExpandPercent;

			double percent = ToolbarAppearance.OpacityPercent;
			this.OpacitySlider.Value = percent;
			this.OpacityNumberBox.Value = percent;
		}

		// ================= start with Windows =================

		private void AutoStartSwitch_Toggled(object sender, RoutedEventArgs e)
		{
			if (this._loading)
			{
				return;
			}
			bool target = this.AutoStartSwitch.IsOn;
			if (TrayIconService.SetAutoStart(target))
			{
				return;
			}
			// Writing the registry failed: flip the switch back and say why.
			this._loading = true;
			this.AutoStartSwitch.IsOn = !target;
			this._loading = false;
			this.ShowHint(Loc.T("StartupAutoStartFailed"));
		}

		// ================= preload =================

		private void PreloadSwitch_Toggled(object sender, RoutedEventArgs e)
		{
			if (this._loading)
			{
				return;
			}
			ViewHelper.IsPreloadEnabled = this.PreloadSwitch.IsOn;
		}

		// ================= prefetch =================

		private void PrefetchSwitch_Toggled(object sender, RoutedEventArgs e)
		{
			if (this._loading)
			{
				return;
			}
			ViewHelper.IsPrefetchEnabled = this.PrefetchSwitch.IsOn;
		}

		// ================= thumbnail export resolution =================

		/// <summary>Highlights the item matching the stored tier; unknown falls back to 540.</summary>
		private void SelectThumbnailExportHeight(int height)
		{
			foreach (object item in this.ThumbnailExportComboBox.Items)
			{
				ComboBoxItem box = item as ComboBoxItem;
				if (box != null && string.Equals(box.Tag as string, height.ToString(), StringComparison.Ordinal))
				{
					this.ThumbnailExportComboBox.SelectedItem = box;
					return;
				}
			}
			// Stored value nobody put in the list (a hand-edited config): reset to
			// the default tier rather than leaving a dead selection.
			foreach (object item in this.ThumbnailExportComboBox.Items)
			{
				ComboBoxItem box = item as ComboBoxItem;
				if (box != null && string.Equals(box.Tag as string, "540", StringComparison.Ordinal))
				{
					this.ThumbnailExportComboBox.SelectedItem = box;
					return;
				}
			}
		}

		private void ThumbnailExportComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
		{
			if (this._loading)
			{
				return;
			}
			ComboBoxItem selected = this.ThumbnailExportComboBox.SelectedItem as ComboBoxItem;
			int height;
			// 0 is a real tier here - the deck's own size - so the parse must
			// distinguish "no parse" from a genuine 0.
			if (selected == null || !int.TryParse(selected.Tag as string, out height))
			{
				this.SelectThumbnailExportHeight(540);
				return;
			}
			ViewHelper.ThumbnailExportHeight = height;
		}

		// ================= theme =================

		/// <summary>Highlights the item matching the stored mode; unknown falls back to system.</summary>
		private void SelectTheme(string mode)
		{
			foreach (object item in this.ThemeComboBox.Items)
			{
				ComboBoxItem box = item as ComboBoxItem;
				if (box != null && string.Equals(box.Tag as string, mode, StringComparison.OrdinalIgnoreCase))
				{
					this.ThemeComboBox.SelectedItem = box;
					return;
				}
			}
			this.ThemeComboBox.SelectedIndex = 0;
		}

		private void ThemeComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
		{
			if (this._loading)
			{
				return;
			}
			ComboBoxItem selected = this.ThemeComboBox.SelectedItem as ComboBoxItem;
			string mode = selected != null && selected.Tag is string ? (string)selected.Tag : ToolbarTheme.ModeSystem;
			ViewHelper.ThemeMode = mode;
			// Two writes, both safe to double-run: the MahApps theme for whatever
			// library control reads it (the settings window's chrome and the
			// toggle switches), and this app's own brush set.
			ToolbarTheme.SwitchMahAppsTheme();
			ToolbarTheme.Apply();
		}

		// ================= language =================

		/// <summary>Highlights the item matching the stored language; unknown falls back to system.</summary>
		private void SelectLanguage(string mode)
		{
			foreach (object item in this.LanguageComboBox.Items)
			{
				ComboBoxItem box = item as ComboBoxItem;
				if (box != null && string.Equals(box.Tag as string, mode, StringComparison.OrdinalIgnoreCase))
				{
					this.LanguageComboBox.SelectedItem = box;
					return;
				}
			}
			this.LanguageComboBox.SelectedIndex = 0;
		}

		private void LanguageComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
		{
			if (this._loading)
			{
				return;
			}
			ComboBoxItem selected = this.LanguageComboBox.SelectedItem as ComboBoxItem;
			string mode = selected != null && selected.Tag is string ? (string)selected.Tag : Loc.ModeSystem;
			if (string.Equals(mode, ViewHelper.LanguageMode, StringComparison.OrdinalIgnoreCase))
			{
				return;
			}
			// Saved now, applied at the next launch: the strings the open
			// windows already resolved from the resx store stay as they are -
			// there is no live re-resolution in WPF, and rebuilding the whole
			// UI for it is not worth it.
			ViewHelper.LanguageMode = mode;
			this.ShowHint(Loc.T("LanguageChangedHint"));
		}

		// ================= opacity =================

		// .NET Framework's Slider.ValueChanged uses RoutedPropertyChangedEventArgs<double>
		// (RangeBaseValueChangedEventArgs<T> only exists from .NET 5 on).
		private void OpacitySlider_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
		{
			if (this._loading || e.NewValue < 0)
			{
				return;
			}
			this._loading = true;
			this.OpacityNumberBox.Value = e.NewValue;
			this._loading = false;
			ToolbarAppearance.SetOpacityPercent(e.NewValue);
		}

		// MahApps' NumericUpDown: Value is a nullable double and ValueChanged
		// carries RoutedPropertyChangedEventArgs<double?>. A null Value means the
		// text box holds something that is not a number yet - ignore it and wait
		// for the next change.
		private void OpacityNumberBox_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double?> e)
		{
			if (this._loading || this.OpacityNumberBox.Value == null)
			{
				return;
			}
			double value = this.OpacityNumberBox.Value.Value;
			if (value < 0)
			{
				return;
			}
			this._loading = true;
			this.OpacitySlider.Value = value;
			this._loading = false;
			ToolbarAppearance.SetOpacityPercent(value);
		}

		private void ResetOpacityButton_Click(object sender, RoutedEventArgs e)
		{
			this._loading = true;
			this.OpacitySlider.Value = ToolbarAppearance.DefaultOpacity * 100.0;
			this.OpacityNumberBox.Value = this.OpacitySlider.Value;
			this._loading = false;
			ToolbarAppearance.Opacity = ToolbarAppearance.DefaultOpacity;
		}

		// ================= side toolbars: idle dim =================

		// Both boxes follow the same _loading pattern as the opacity pair: the
		// value written into them at load time raises ValueChanged, and the
		// handler must not treat the app's own write as the user's.

		private void SidebarsIdleSecondsBox_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double?> e)
		{
			if (this._loading || this.SidebarsIdleSecondsBox.Value == null)
			{
				return;
			}
			int seconds = (int)Math.Round(this.SidebarsIdleSecondsBox.Value.Value);
			if (seconds == ViewHelper.SidebarsIdleSeconds)
			{
				return;
			}
			ViewHelper.SidebarsIdleSeconds = seconds;
		}

		private void SidebarsIdleOpacityBox_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double?> e)
		{
			if (this._loading || this.SidebarsIdleOpacityBox.Value == null)
			{
				return;
			}
			int percent = (int)Math.Round(this.SidebarsIdleOpacityBox.Value.Value);
			if (percent == ViewHelper.SidebarsIdleOpacityPercent)
			{
				return;
			}
			ViewHelper.SidebarsIdleOpacityPercent = percent;
		}

		private void PanelExpandPercentBox_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double?> e)
		{
			if (this._loading || this.PanelExpandPercentBox.Value == null)
			{
				return;
			}
			int percent = (int)Math.Round(this.PanelExpandPercentBox.Value.Value);
			if (percent == ViewHelper.PanelExpandPercent)
			{
				return;
			}
			// Written straight to the config; the open path re-reads it on every
			// open (MainWindow.ThumbnailPanelCapHeight), so the next panel opens
			// with the new cap and nothing else has to be told.
			ViewHelper.PanelExpandPercent = percent;
		}

		// ================= logs =================

		/// <summary>Highlights the item matching the stored threshold; unknown falls back to 20.</summary>
		private void SelectLogAutoCleanThreshold(int thresholdMB)
		{
			foreach (object item in this.LogCleanComboBox.Items)
			{
				ComboBoxItem box = item as ComboBoxItem;
				if (box != null && string.Equals(box.Tag as string, thresholdMB.ToString(), StringComparison.Ordinal))
				{
					this.LogCleanComboBox.SelectedItem = box;
					return;
				}
			}
			foreach (object item in this.LogCleanComboBox.Items)
			{
				ComboBoxItem box = item as ComboBoxItem;
				if (box != null && string.Equals(box.Tag as string, "20", StringComparison.Ordinal))
				{
					this.LogCleanComboBox.SelectedItem = box;
					return;
				}
			}
		}

		private void LogSwitch_Toggled(object sender, RoutedEventArgs e)
		{
			if (this._loading)
			{
				return;
			}
			ViewHelper.IsLogEnabled = this.LogSwitch.IsOn;
		}

		private void LogCleanComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
		{
			if (this._loading)
			{
				return;
			}
			ComboBoxItem selected = this.LogCleanComboBox.SelectedItem as ComboBoxItem;
			int threshold;
			if (selected == null || !int.TryParse(selected.Tag as string, out threshold))
			{
				this.SelectLogAutoCleanThreshold(20);
				return;
			}
			ViewHelper.LogAutoCleanThreshold = threshold;
		}

		private void CleanLogButton_Click(object sender, RoutedEventArgs e)
		{
			Log.CleanAll();
			this.RefreshLogSizeText();
		}

		private void RefreshLogSizeText()
		{
			this.LogSizeText.Text = Log.DescribeSize();
		}

		// ================= misc =================

		private void CloseButton_Click(object sender, RoutedEventArgs e)
		{
			if (this._owner != null)
			{
				this._owner.Close();
			}
		}

		// A plain system MessageBox: the window it used to hang off was a
		// ModernWpf ContentDialog, which needs a live MetroWindow plumbing that
		// is not worth keeping for a one-line notice.
		private void ShowHint(string message)
		{
			try
			{
				MessageBox.Show(message, Loc.T("HintTitle"), MessageBoxButton.OK, MessageBoxImage.Information);
			}
			catch (Exception)
			{
				// No usable owner window: stay quiet, the switch has already been put back.
			}
		}

		// ================= texts for the About section =================

		public string AppVersion
		{
			get
			{
				Assembly assembly = Assembly.GetExecutingAssembly();
				AssemblyInformationalVersionAttribute info = assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>();
				string version = info != null && !string.IsNullOrEmpty(info.InformationalVersion)
					? info.InformationalVersion
					: assembly.GetName().Version.ToString();
				AssemblyTitleAttribute title = assembly.GetCustomAttribute<AssemblyTitleAttribute>();
				string name = title != null && !string.IsNullOrEmpty(title.Title) ? title.Title : "SimplePPSX";
				return name + "  " + version;
			}
		}

		public string AppCopyright
		{
			get
			{
				Assembly assembly = Assembly.GetExecutingAssembly();
				AssemblyCopyrightAttribute copyright = assembly.GetCustomAttribute<AssemblyCopyrightAttribute>();
				return copyright != null ? copyright.Copyright : string.Empty;
			}
		}

		public string AppDescription
		{
			get
			{
				Assembly assembly = Assembly.GetExecutingAssembly();
				AssemblyDescriptionAttribute description = assembly.GetCustomAttribute<AssemblyDescriptionAttribute>();
				return description != null ? description.Description : "PowerPoint presentation toolbar";
			}
		}

		}
}
