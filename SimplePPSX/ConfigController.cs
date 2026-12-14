using System;
using System.IO;

namespace SimplePPSX
{
	// Token: 0x02000027 RID: 39
	internal class ConfigController : IniSetting
	{
		// Token: 0x0600014C RID: 332 RVA: 0x0000564F File Offset: 0x0000384F
		public ConfigController(string settingPath, string section)
			: base(settingPath, section)
		{
			if (!File.Exists(settingPath))
			{
				base.SetSettingValue(ConfigController.IsNeedStartKey, true, section);
			}
		}

		// Token: 0x17000035 RID: 53
		// (get) Token: 0x0600014D RID: 333 RVA: 0x0000566E File Offset: 0x0000386E
		// (set) Token: 0x0600014E RID: 334 RVA: 0x0000567C File Offset: 0x0000387C
		public bool IsComOk
		{
			get
			{
				return base.GetSettingValue(ConfigController.IsComOkKey, true);
			}
			set
			{
				base.SetSettingValue(ConfigController.IsComOkKey, value);
			}
		}

		// Token: 0x17000036 RID: 54
		// (get) Token: 0x0600014F RID: 335 RVA: 0x0000568A File Offset: 0x0000388A
		// (set) Token: 0x06000150 RID: 336 RVA: 0x00005698 File Offset: 0x00003898
		public bool IsInitApplicationSuccessful
		{
			get
			{
				return base.GetSettingValue(ConfigController.IsInitApplicationSuccessfulKey, true);
			}
			set
			{
				base.SetSettingValue(ConfigController.IsInitApplicationSuccessfulKey, value);
			}
		}

		// Token: 0x17000037 RID: 55
		// (get) Token: 0x06000151 RID: 337 RVA: 0x000056A6 File Offset: 0x000038A6
		// (set) Token: 0x06000152 RID: 338 RVA: 0x000056B4 File Offset: 0x000038B4
		public bool IsNeedStart
		{
			get
			{
				return base.GetSettingValue(ConfigController.IsNeedStartKey, true);
			}
			set
			{
				base.SetSettingValue(ConfigController.IsNeedStartKey, value);
			}
		}

		// Token: 0x17000038 RID: 56
		// (get) Token: 0x06000153 RID: 339 RVA: 0x000056C2 File Offset: 0x000038C2
		// (set) Token: 0x06000154 RID: 340 RVA: 0x000056D4 File Offset: 0x000038D4
		public string OfficeVersion
		{
			get
			{
				return base.GetSettingValue(ConfigController.OfficeVersionKey, "");
			}
			set
			{
				base.SetSettingValue(ConfigController.OfficeVersionKey, value);
			}
		}

		// Token: 0x17000039 RID: 57
		// (get) Token: 0x06000155 RID: 341 RVA: 0x000056E2 File Offset: 0x000038E2
		// (set) Token: 0x06000156 RID: 342 RVA: 0x000056F0 File Offset: 0x000038F0
		public bool IsShowing
		{
			get
			{
				return base.GetSettingValue(ConfigController.IsShowingKey, false);
			}
			set
			{
				base.SetSettingValue(ConfigController.IsShowingKey, value);
			}
		}


		// Token: 0x1700003B RID: 59
		// (get) Token: 0x06000159 RID: 345 RVA: 0x0000571E File Offset: 0x0000391E
		// (set) Token: 0x0600015A RID: 346 RVA: 0x0000572C File Offset: 0x0000392C
		public bool IsPptShowTypeSpeaker
		{
			get
			{
				return base.GetSettingValue(ConfigController.IsPptShowTypeSpeakerKey, true);
			}
			set
			{
				base.SetSettingValue(ConfigController.IsPptShowTypeSpeakerKey, value);
			}
		}

		// Token: 0x04000064 RID: 100
		private static readonly string IsComOkKey = "IsComOk";

		// Token: 0x04000065 RID: 101
		private static readonly string IsShowingKey = "IsShowing";

		// Token: 0x04000066 RID: 102
		private static readonly string IsNeedStartKey = "IsNeedStart";

		// Token: 0x04000067 RID: 103
		private static readonly string OfficeVersionKey = "OfficeVersion";

		// Token: 0x04000068 RID: 104
		// Token: 0x04000069 RID: 105
		private static readonly string IsPptShowTypeSpeakerKey = "IsPptShowTypeSpeaker";

		/// <summary>
		/// Build the overlay window at start-up rather than at the first
		/// presentation. On by default: the entry animation needs a window that has
		/// already been presented, and paying for that once at start-up is cheaper
		/// than paying for it in the middle of show-begin.
		/// </summary>
		public bool IsPreload
		{
			get
			{
				return base.GetSettingValue(ConfigController.IsPreloadKey, true);
			}
			set
			{
				base.SetSettingValue(ConfigController.IsPreloadKey, value);
			}
		}

		/// <summary>
		/// Fetch every thumbnail as soon as a presentation starts, rather than
		/// only when the panel is first opened. On by default, so the panel comes
		/// up complete; off moves the pass to the first open, which starts the
		/// show with less work behind the entry animation.
		/// </summary>
		public bool IsPrefetch
		{
			get
			{
				return base.GetSettingValue(ConfigController.IsPrefetchKey, true);
			}
			set
			{
				base.SetSettingValue(ConfigController.IsPrefetchKey, value);
			}
		}

		// Token: 0x0400006A RID: 106
		private static readonly string IsInitApplicationSuccessfulKey = "IsInitApplicationSuccessful";

		private static readonly string IsPreloadKey = "IsPreload";

		private static readonly string IsPrefetchKey = "IsPrefetch";

		/// <summary>
		/// The colour mode of the interface: system / light / dark, as stored.
		/// system follows whatever Windows is set to, live; the other two pin it.
		/// </summary>
		public string ThemeMode
		{
			get
			{
				return base.GetSettingValue(ConfigController.ThemeModeKey, ToolbarTheme.ModeSystem);
			}
			set
			{
				base.SetSettingValue(ConfigController.ThemeModeKey, value);
			}
		}

		private static readonly string ThemeModeKey = "ThemeMode";

		/// <summary>
		/// The height tier thumbnails are exported at, in pixels: 270 / 540 / 1080 /
		/// 2160. Width follows the deck's aspect ratio, so one number is enough.
		/// 0 means the original size - the deck's own dimensions read straight over
		/// as pixels, which is PowerPoint's native 96 DPI export scale.
		/// This is the EXPORT job's resolution - the JPG files on disk - not the
		/// decode size on screen, which stays display-driven.
		/// </summary>
		public int ThumbnailExportHeight
		{
			get
			{
				return base.GetSettingValue(ConfigController.ThumbnailExportHeightKey, 540);
			}
			set
			{
				base.SetSettingValue(ConfigController.ThumbnailExportHeightKey, value);
			}
		}

		private static readonly string ThumbnailExportHeightKey = "ThumbnailExportHeight";

		/// <summary>
		/// How many seconds of no keyboard / mouse / stylus input anywhere in the
		/// system before the side toolbars dim. 0 turns the idle dim off.
		/// The centre toolbar never takes part.
		/// </summary>
		public int SidebarsIdleSeconds
		{
			get
			{
				return base.GetSettingValue(ConfigController.SidebarsIdleSecondsKey, 5);
			}
			set
			{
				base.SetSettingValue(ConfigController.SidebarsIdleSecondsKey, value);
			}
		}

		private static readonly string SidebarsIdleSecondsKey = "SidebarsIdleSeconds";

		/// <summary>
		/// The opacity the side toolbars dim TO, in percent, read as an absolute
		/// value (30 means the bars end up at 30% opacity). A floor of 5 is
		/// applied by the dimmer, so a typo cannot make them invisible.
		/// </summary>
		public int SidebarsIdleOpacityPercent
		{
			get
			{
				return base.GetSettingValue(ConfigController.SidebarsIdleOpacityKey, 30);
			}
			set
			{
				base.SetSettingValue(ConfigController.SidebarsIdleOpacityKey, value);
			}
		}

		private static readonly string SidebarsIdleOpacityKey = "SidebarsIdleOpacity";

		/// <summary>
		/// How far an opening panel may extend upward, as a percentage of the room
		/// between the toolbar row and the top of the screen. Default 50: a panel
		/// unfolds to half of what is above its toolbar. Consumed by
		/// MainWindow's thumbnail open path (ThumbnailPanelCapHeight); the
		/// settings page prints and edits it.
		/// </summary>
		public int PanelExpandPercent
		{
			get
			{
				return base.GetSettingValue(ConfigController.PanelExpandPercentKey, 50);
			}
			set
			{
				base.SetSettingValue(ConfigController.PanelExpandPercentKey, value);
			}
		}

		private static readonly string PanelExpandPercentKey = "PanelExpandPercent";

		/// <summary>
		/// The interface language: "system" (follow the OS), "zh" (Simplified
		/// Chinese, the neutral resource set) or "en". Applied at start-up only;
		/// the settings page saves it and tells the user it takes effect on the
		/// next launch.
		/// </summary>
		public string LanguageMode
		{
			get
			{
				return base.GetSettingValue(ConfigController.LanguageModeKey, "system");
			}
			set
			{
				base.SetSettingValue(ConfigController.LanguageModeKey, value);
			}
		}

		private static readonly string LanguageModeKey = "Language";

		/// <summary>
		/// Whether the app keeps logs at all. On by default - the log is a
		/// diagnostic aid, but files that exist only to be empty are files some
		/// users would rather not have.
		/// </summary>
		public bool LogEnabled
		{
			get
			{
				return base.GetSettingValue(ConfigController.LogEnabledKey, true);
			}
			set
			{
				base.SetSettingValue(ConfigController.LogEnabledKey, value);
			}
		}

		/// <summary>
		/// The size a log file may reach before start-up clears it, in megabytes.
		/// 0 means never auto-clean. The files append forever, so a size cap is
		/// the only threshold that can actually fire.
		/// </summary>
		public int LogAutoCleanThreshold
		{
			get
			{
				return base.GetSettingValue(ConfigController.LogAutoCleanKey, 20);
			}
			set
			{
				base.SetSettingValue(ConfigController.LogAutoCleanKey, value);
			}
		}

		private static readonly string LogEnabledKey = "LogEnabled";

		private static readonly string LogAutoCleanKey = "LogAutoCleanMB";
	}
}
