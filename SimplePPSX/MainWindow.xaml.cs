using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Microsoft.Office.Interop.PowerPoint;

namespace SimplePPSX
{
	/// <summary>
	/// The transparent full-screen overlay that floats above PowerPoint while a
	/// presentation is running: three toolbars plus two thumbnail panels.
	///
	/// Division of labour:
	///   - MainWindow.xaml only declares the z-order and the empty hosting Grids,
	///   - the three toolbars are pinned to the bottom edge, left / center / right
	///     (ApplyToolbarPlacements),
	///   - the rise / sink comes from <see cref="ToolbarAnimation"/> (0.5s, all
	///     linear),
	///   - the backdrop colours come from ToolbarBackgroundBrush, which is the very
	///     brush the opacity setting drives.
	/// </summary>
	public partial class MainWindow : Window
	{
		private bool IsTransparent
		{
			get
			{
				return base.Opacity < 0.1;
			}
		}

		/// <summary>Set while exiting: the timer stops touching COM.</summary>
		public bool IsExiting { get; set; }

		/// <summary>
		/// Never let this window actually close.
		///
		/// MainWindow is built ONCE, in ViewHelper.BuildViews, and reused for every
		/// presentation. A Window that has been closed cannot be shown again, so any
		/// close - by Alt+F4, by a stray Close(), by a style that sets CanClose - ends
		/// the toolbar overlay for the rest of the session: the next presentation builds
		/// no views (BuildViews returns early because MainWindow is not null) and no
		/// toolbar ever appears again, with no way to bring it back short of restarting
		/// the app. That is exactly "Alt+F4 closes it and it never comes back".
		///
		/// SetAltF4Enabled(false) was supposed to prevent this by swallowing the key,
		/// but it only does so while this window has keyboard focus - and the overlay is
		/// a click-through window that normally does NOT have focus, since PowerPoint's
		/// slideshow holds it. So Alt+F4 reached Windows, which closed the window.
		///
		/// Cancelling the close is the reliable place to stop it, because it does not
		/// depend on focus: the window is only ever hidden here, never destroyed, and
		/// ShowBegin can always bring it back. The one legitimate close is the tray's
		/// Exit, which sets IsExiting first.
		/// </summary>
		protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
		{
			if (!this.IsExiting)
			{
				e.Cancel = true;
				this.HiddenWindow();
				return;
			}

			base.OnClosing(e);
		}

		public DispatcherTimer UpdateTimer { get; set; }

		public bool IsNeedUpdateTimer { get; set; } = true;

		/// <summary>Is the left thumbnail panel open?</summary>
		public bool IsLeftSlideManagerViewShowed { get; set; }

		/// <summary>Is the right thumbnail panel open?</summary>
		public bool IsRightSlideManagerViewShowed { get; set; }

		/// <summary>Left thumbnail panel, created in MainWindow_Loaded.</summary>
		public SlideThumbnailPanel LeftThumbnailPanel { get; private set; }

		/// <summary>Right thumbnail panel, created in MainWindow_Loaded.</summary>
		public SlideThumbnailPanel RightThumbnailPanel { get; private set; }

		/// <summary>
		/// True once MainWindow_Loaded has run - that is, once the window itself is
		/// built. Only used for diagnostics; what decides whether show-begin reaches
		/// this window is IsShowBeginSubscribed.
		/// </summary>
		internal bool IsWindowLoaded
		{
			get
			{
				return this._isWindowLoaded;
			}
		}

		/// <summary>
		/// True once MainWindow_Loaded has run. Loaded fires again after Hide() - the
		/// Alt+F4 path hides the window rather than closing it - and everything in
		/// there is one-time: running it twice would add the toolbars twice and
		/// subscribe ShowBegin twice, which is how show-begin ends up executing twice.
		/// </summary>
		private bool _isWindowLoaded;

		/// <summary>Have the five toolbars been put into their hosts yet?</summary>
		private bool _toolbarsAttached;

		/// <summary>
		/// Are the four side toolbars folded away with the centre bar? A fold never
		/// survives a presentation; see _pptOperatorShowBegin.
		/// </summary>
		private bool _isSideToolbarsFolded;

		/// <summary>
		/// Safety net for the entry animation. See <see cref="PlayEntryAnimation"/>.
		/// </summary>
		private DispatcherTimer _entryFrameTimer;

		/// <summary>The frame handler the entry animation is waiting on, if it has one.</summary>
		private EventHandler _entryRenderingHandler;

		/// <summary>The one-shot hold before the analysis runs. See StartAnalysisAfterEntry.</summary>
		private DispatcherTimer _analysisDelayTimer;

		/// <summary>One pipeline start per show. See StartThumbnailPipeline.</summary>
		private bool _thumbnailPipelineStarted;

		public MainWindow()
		{
			this.InitializeComponent();
			base.DataContext = this;
			this.UpdateTimer = new DispatcherTimer
			{
				Interval = TimeSpan.FromMilliseconds(MainWindow.TimerSpan)
			};
			this.UpdateTimer.Tick += this.UpdateTimerTick;
			this._releaseTimer = new DispatcherTimer
			{
				Interval = TimeSpan.FromMilliseconds(MainWindow.ReleaseTimerSpan)
			};
			this._releaseTimer.Tick += this.ReleaseTimerTick;
			// The side toolbars' idle dim: half a second is granular enough for a
			// "no input for N seconds" readout - see the SideToolbarsIdleDim block.
			this._idleDimTimer = new DispatcherTimer
			{
				Interval = TimeSpan.FromMilliseconds(500)
			};
			this._idleDimTimer.Tick += this.SideToolbarsIdleDimTick;
			this._idleDimTimer.Start();
			base.Loaded += this.MainWindow_Loaded;
			base.PreviewKeyDown += this.MainWindow_KeyDown;
			base.SizeChanged += this.MainWindow_SizeChanged;
			base.LocationChanged += this.MainWindow_LocationChanged;
			base.ManipulationBoundaryFeedback += delegate(object s, ManipulationBoundaryFeedbackEventArgs args)
			{
				args.Handled = true;
			};

			// A thumbnail panel is as wide as the side toolbar it stands on, and that
			// width is measured rather than written down - so a toolbar that changes
			// size has to re-run the placement or the panels keep the width they
			// happened to have.
			//
			// This cannot be left to MainWindow_SizeChanged. At the first layout the
			// toolbars are still Collapsed - the entry animation is what reveals them -
			// so all four hosts measure 0 and both panel widths come out as NaN. The
			// toolbars' own SizeChanged is the only event that fires once they have
			// actually been measured.
			FrameworkElement[] toolbarHosts =
			{
				this.LeftBottomToolbarHost,
				this.CenterToolbarHost,
				this.RightBottomToolbarHost
			};
			foreach (FrameworkElement host in toolbarHosts)
			{
				host.SizeChanged += delegate
				{
					this.ApplyToolbarPlacements();
				};
			}

			// The COM subscriptions live here rather than in MainWindow_Loaded. What
			// decides whether show-begin reaches this window by itself is this - not
			// Loaded, which is a side effect of Show() and can fail or be delayed by
			// the preload switch. ViewHelper.Instance_ShowBegin reads
			// IsShowBeginSubscribed to know whether to call in directly, and getting
			// that wrong either way costs the whole show: two runs of show-begin
			// (two entry animations armed, two analysis passes queued) or none.
			PptOperator.Instance.ShowBegin += this._pptOperatorShowBegin;
			PptOperator.Instance.ShowEnd += this._pptOperatorShowEnd;
			PptOperator.Instance.NextSlide += this.PptOperatorNextSlide;
			this.IsShowBeginSubscribed = true;
		}

		/// <summary>
		/// True once the COM events above are wired: from then on show-begin reaches
		/// this window through the event itself. Read by ViewHelper.Instance_ShowBegin.
		/// </summary>
		internal bool IsShowBeginSubscribed { get; private set; }

		private void MainWindow_Loaded(object sender, RoutedEventArgs e)
		{
			if (this._isWindowLoaded)
			{
				return;
			}
			this._isWindowLoaded = true;

			// Both thumbnail panels, both bound to the same SlideItems. The side
			// flag is what the entry templates read to choose which side of the
			// image the page number stands on: the left panel keeps it on the
			// image's left, the right panel moves it to the image's right.
			this.LeftThumbnailPanel = new SlideThumbnailPanel();
			this.LeftThumbnailPanel.IsLeftSide = true;
			this.RightThumbnailPanel = new SlideThumbnailPanel();
			this.LeftThumbnailHost.Children.Add(this.LeftThumbnailPanel);
			this.RightThumbnailHost.Children.Add(this.RightThumbnailPanel);
			this.LeftThumbnailPanel.SlideListBox.ManipulationBoundaryFeedback += delegate(object s, ManipulationBoundaryFeedbackEventArgs args)
			{
				args.Handled = true;
			};
			this.RightThumbnailPanel.SlideListBox.ManipulationBoundaryFeedback += delegate(object s, ManipulationBoundaryFeedbackEventArgs args)
			{
				args.Handled = true;
			};

			// A click on a thumbnail, or on the number above it, moves the show. The
			// panels do the hit testing; MainWindow does the moving, because it is the
			// only place that knows how a slide is addressed in the running show (a
			// custom show, a slide range, a starting offset).
			this.LeftThumbnailPanel.SlideRequested += this.ThumbnailPanel_SlideRequested;
			this.RightThumbnailPanel.SlideRequested += this.ThumbnailPanel_SlideRequested;

			// The entries are sized from what the panel's ScrollViewer leaves over, and
			// the panel works that out for itself - it is the only thing that can see
			// its own scrollbar. This is the only way the answer reaches us: the panel
			// is as wide as the toolbar beside it, and neither of those changes width
			// when the scrollbar takes its share, so nothing else would fire.
			this.LeftThumbnailPanel.ContentWidthChanged += this.ThumbnailPanel_ContentWidthChanged;
			this.RightThumbnailPanel.ContentWidthChanged += this.ThumbnailPanel_ContentWidthChanged;

			// The panels sit above the click-through mask now, so they have to close
			// themselves when the press lands on their backing. See DismissRequested.
			SlideThumbnailPanel leftPanel = this.LeftThumbnailPanel;
			this.LeftThumbnailPanel.DismissRequested += delegate
			{
				this.HideThumbnailPanel(leftPanel);
			};
			SlideThumbnailPanel rightPanel = this.RightThumbnailPanel;
			this.RightThumbnailPanel.DismissRequested += delegate
			{
				this.HideThumbnailPanel(rightPanel);
			};

			// The horizontal side toolbars serve every Office version now; the old
			// vertical variant was removed. The row sits along the bottom edge
			// (ApplyToolbarPlacements lays out left / center / right).
			//
			// The attachment itself lives in EnsureToolbarsAttached, not here: with the
			// preload switch on, this window loads at start-up, when the presentation
			// app is not attached yet. Attaching then and never rebuilding is what
			// that would cost, so the toolbars are only attached once the version is
			// known (or at show-begin, which is where this always used to run).
			if (PptVersionManager.SoftWareType != null)
			{
				this.EnsureToolbarsAttached();
			}

			// Both tool panels belong to BottomArea (it owns their state and their slider)
			// but are hosted above the toolbar row, so showing one does not push the
			// toolbars around. Only one is ever up, so the stack is one tall at most.
			if (ViewHelper.BottomArea.EraserPanel != null)
			{
				this.EraserPanelHost.Children.Add(ViewHelper.BottomArea.EraserPanel);
			}
			if (ViewHelper.BottomArea.ColorPanel != null)
			{
				this.ColorPanelHost.Children.Add(ViewHelper.BottomArea.ColorPanel);
			}

			base.Width = SystemParameters.PrimaryScreenWidth;
			base.Height = SystemParameters.PrimaryScreenHeight;

			this.ApplyToolbarPlacements();
			this.AdjustFontSizeAndStyle();
			this.HookToolMenuDismissal();
			this.SubscribeSelectionChangedEvent();
			this._gesture = new Gesture();
			this._gesture.ChangeGestureScope();
			WindowsApi.SetPopupParameter();

			// No entry animation here any more. Loaded runs at start-up when the window
			// is preloaded, and a rise played then would be spent on a window nobody can
			// see - the toolbars would simply be there, at rest, by the time the show
			// starts. _pptOperatorShowBegin is what plays it now, once per presentation,
			// so the animation is always spent on the moment it is supposed to be seen.
		}

		/// <summary>
		/// Puts the three toolbar hosts' children in place. Idempotent, because the
		/// window can load before the presentation app is attached (see
		/// MainWindow_Loaded) and show-begin must not add a second copy.
		/// </summary>
		private void EnsureToolbarsAttached()
		{
			if (this._toolbarsAttached)
			{
				return;
			}
			this._toolbarsAttached = true;

			this.LeftBottomToolbarHost.Children.Add(ViewHelper.LeftBottomArea);
			this.RightBottomToolbarHost.Children.Add(ViewHelper.RightBottomArea);
			this.CenterToolbarHost.Children.Add(ViewHelper.BottomArea);
		}

		/// <summary>
		/// The entry animation: left, center and right toolbar rise together
		/// over 0.5 seconds, with the thumbnail panels one layer below them (they play
		/// the same animation when the user opens them).
		///
		/// Played from _pptOperatorShowBegin on every presentation, not from Loaded -
		/// a preloaded window loads once at start-up, long before there is anything to
		/// animate onto.
		///
		/// The rise does not start here. It starts on the first frame that actually
		/// draws the toolbars - see <see cref="StartEntryAnimationOnFirstFrame"/>.
		/// </summary>
		private void PlayEntryAnimation()
		{
			// Put every host on screen now, but at zero opacity, so it is laid out and
			// painted (an invisible element still takes part in layout) while the rise
			// waits. Nothing is showing for this one frame: that is the point.
			this.SetEntryHostsPrepared(true);

			this.StartEntryAnimationOnFirstFrame();

			// The thumbnail panels start closed, so they are not part of the entry
			// animation; see ToggleThumbnailPanel for when they play it.
		}

		/// <summary>Visibility and zero opacity for the five toolbar hosts.</summary>
		private void SetEntryHostsPrepared(bool prepared)
		{
			// The idle dim's state flag is cleared with the clocks: the entry reset
			// is about to write the hosts' base opacity by hand (0 or 1), and the
			// flag must not claim a dim the hosts no longer hold - if it stayed,
			// an idle user would keep the sides bright for a whole show. The next
			// tick re-decides from scratch.
			this._sidesDimmed = false;
			// The opacity clock goes first, because these are base values and an active
			// clock wins over them: the idle-dim storyboards leave the side toolbars
			// holding 30%, and prepared has to make them invisible. Anything left over
			// from the last presentation - a fold's sink, a rise still in flight - is a
			// TRANSFORM, and it cannot show anything while the opacity reads zero;
			// FloatUp cancels it when the rise actually starts.
			this.LeftBottomToolbarHost.BeginAnimation(UIElement.OpacityProperty, null);
			this.CenterToolbarHost.BeginAnimation(UIElement.OpacityProperty, null);
			this.RightBottomToolbarHost.BeginAnimation(UIElement.OpacityProperty, null);

			this.SetToolbarsOpacity(prepared ? 0.0 : 1.0);
			this.LeftBottomToolbarHost.Visibility = Visibility.Visible;
			this.CenterToolbarHost.Visibility = Visibility.Visible;
			this.RightBottomToolbarHost.Visibility = Visibility.Visible;
		}

		/// <summary>
		/// Starts the rise on the first rendered frame that contains the toolbars.
		///
		/// Why not straight away: a WPF clock counts in wall-clock time, not in frames.
		/// The show-begin path is busy - the toolbars are built, the slide is exported,
		/// the window makes its first present - and any of that can sit on the UI thread
		/// for longer than the whole 0.5 second rise. The clock then runs out while not
		/// one frame of it has been drawn, and all the user ever sees is the toolbar
		/// standing still, which is exactly the "no rise animation" report.
		///
		/// Waiting for a frame that already contains the toolbars means the first thing
		/// the animation does is what gets drawn. CompositionTarget.Rendering fires once
		/// per presented frame, so the handler is removed on the first call; the timer is
		/// only there in case no frame comes (the window is covered, or the show ended
		/// first), so the toolbar cannot be left invisible at zero opacity.
		/// </summary>
		private void StartEntryAnimationOnFirstFrame()
		{
			// Two shows within one frame interval would otherwise arm this twice, and
			// both handlers would rise the toolbars - the second one restarting the
			// animation the first had just begun.
			this.StopEntryRendering();
			this.StopEntryFrameTimer();

			bool started = false;
			EventHandler onRendering = null;

			onRendering = delegate (object sender, EventArgs e)
			{
				if (started)
				{
					return;
				}
				started = true;
				this.StopEntryRendering();
				this.StopEntryFrameTimer();
				Log.WriteDebug("entry rise: first rendered frame");
				this.RaiseToolbars();
			};
			this._entryRenderingHandler = onRendering;
			CompositionTarget.Rendering += onRendering;

			DispatcherTimer timer = new DispatcherTimer
			{
				Interval = TimeSpan.FromMilliseconds(MainWindow.EntryAnimationFallbackMilliseconds)
			};
			timer.Tick += delegate (object sender, EventArgs e)
			{
				if (started)
				{
					return;
				}
				started = true;
				this.StopEntryRendering();
				this.StopEntryFrameTimer();
				Log.WriteDebug(string.Format(
					"entry rise: NO frame within {0}ms, forcing the rise",
					MainWindow.EntryAnimationFallbackMilliseconds));
				this.RaiseToolbars();
			};
			this._entryFrameTimer = timer;
			timer.Start();
		}

		private void StopEntryRendering()
		{
			if (this._entryRenderingHandler != null)
			{
				CompositionTarget.Rendering -= this._entryRenderingHandler;
				this._entryRenderingHandler = null;
			}
		}

		private void StopEntryFrameTimer()
		{
			if (this._entryFrameTimer != null)
			{
				this._entryFrameTimer.Stop();
				this._entryFrameTimer = null;
			}
		}

		/// <summary>The three hosts rise together. The panels play their own.</summary>
		private void RaiseToolbars()
		{
			this.SetEntryHostsPrepared(false);
			ToolbarAnimation.FloatUp(this.LeftBottomToolbarHost);
			ToolbarAnimation.FloatUp(this.CenterToolbarHost);
			ToolbarAnimation.FloatUp(this.RightBottomToolbarHost);

			// Counting from here rather than from show-begin: the rise is the thing that
			// must not be disturbed, and this is the moment it starts - whether that was
			// the first frame or the fallback timer.
			this.StartAnalysisAfterEntry();
		}

		/// <summary>
		/// Starts the thumbnail analysis once the entry animation has had the render
		/// loop to itself.
		///
		/// These two used to be queued straight from show-begin, at Normal priority -
		/// which is above Render, so they ran before the rise's first frame and then
		/// kept the UI thread busy for the whole 0.5 seconds the rise needs. A WPF
		/// clock counts wall-clock time, so the animation was over before a single
		/// frame of it had been drawn: the toolbar simply appeared, which is the
		/// "there is no rise animation" report.
		///
		/// One tick of a Background timer, a beat after the rise starts. Background is
		/// below Render, so the tick cannot preempt the frames the animation is made
		/// of. Opening the thumbnail panel earlier than this still works: the panel's
		/// own open path starts the analysis if it has not started yet.
		/// </summary>
		private void StartAnalysisAfterEntry()
		{
			// A presentation that lasted less than the hold would otherwise leave this
			// tick behind to fire into the NEXT one and start the analysis at the wrong
			// moment - which is the moment the rise is supposed to have to itself.
			if (this._analysisDelayTimer != null)
			{
				this._analysisDelayTimer.Stop();
			}

			DispatcherTimer timer = new DispatcherTimer(DispatcherPriority.Background)
			{
				Interval = TimeSpan.FromMilliseconds(MainWindow.EntryRiseSettleMilliseconds)
			};
			this._analysisDelayTimer = timer;
			timer.Tick += delegate
			{
				timer.Stop();
				if (!PptOperator.Instance.IsShowing)
				{
					// The show ended inside the same beat; there is nothing to export
					// from any more and the next one starts its own pass.
					return;
				}

				if (!ViewHelper.IsPrefetchEnabled)
				{
					// Thumbnails are only fetched when the panel is asked for. The
					// deferred show-begin work still runs now: the slide list and
					// the click-disable do not belong to the prefetch.
					PptOperator.Instance.RunDeferredShowBeginWork(null);
					return;
				}

				// The thumbnails are fetched as soon as the show starts, not when the
				// panel is first opened - and the analysis waits behind the deferred
				// show-begin work, which fills in the slide list and the analyzer
				// cache it reads.
				this.StartThumbnailPipeline();
			};
			timer.Start();
		}

		/// <summary>
		/// Starts the thumbnail pipeline for this show, once: the deferred half of
		/// show-begin (PptOperator.RunDeferredShowBeginWork - the slide list, the
		/// file hash and the per-slide click-disable), and only then the analysis
		/// pass and the list build, which need everything it fills in.
		///
		/// Two moments call it: the rise-settle timer above, when the prefetch
		/// switch is on, and the thumbnail panel's own open path - which covers
		/// prefetch being off (the first open is what starts the work) and a panel
		/// opened before the timer got there. The flag is what keeps the two from
		/// stacking a second pass on the first one's turn.
		/// </summary>
		private void StartThumbnailPipeline()
		{
			if (this._thumbnailPipelineStarted)
			{
				return;
			}
			this._thumbnailPipelineStarted = true;

			PptOperator.Instance.RunDeferredShowBeginWork(delegate
			{
				SyntacticSugar.CurrentDispatcherBeginInvoke(new Action(delegate
				{
					PptAnalyzer.CurrentShowPosition = this._currentPageIndex;
					PptAnalyzer.StartAnalyzeAllAsync(AnalyzeRate.Highest);
				}));
				SyntacticSugar.CurrentDispatcherBeginInvoke(new Action(this.AnalyzePpt));
			});
		}

		// ================= placement =================

		/// <summary>
		/// Clicking anywhere in the toolbars other than the menu's own button closes
		/// an open tool menu and returns to the tool that is active.
		///
		/// Hooked on the two side-toolbar hosts, the centre one and the tool panel
		/// stack, in the bubble phase, so it sees the press after anything below has
		/// had its say.
		///
		/// A press that STARTED on one of the three tool buttons is ignored, and that
		/// check is not an optimisation - it is the whole correctness of this handler.
		/// Tunneling runs parent to child, so these host handlers run BEFORE the tool
		/// button's own PreviewMouseLeftButtonDown, not after as the obvious reading
		/// of "handled" suggests. When the dismissal ran first, the third press on a
		/// tool button closed its menu and then the button's own handler immediately
		/// reopened it, with the stale Closed event from the first half landing
		/// afterwards and resetting the open flag. Net effect: the pen colour menu
		/// would not stay open and the cycle stopped working.
		///
		/// So the button decides its own menu, and only a press somewhere else in the
		/// toolbar dismisses.
		/// </summary>
		private void HookToolMenuDismissal()
		{
			FrameworkElement[] hosts =
			{
				this.LeftBottomToolbarHost,
				this.CenterToolbarHost,
				this.RightBottomToolbarHost,
				this.ToolPanelStack
			};

			foreach (FrameworkElement host in hosts)
			{
				// BUBBLE phase, not Preview.
				//
				// In the tunnel phase this handler runs before the button's own, so every
				// press on a tool button dismissed the panel and then the button's handler
				// opened it again in the same press - two opposing animations on one
				// property, and the collapse callback of the first never arrived.
				//
				// In the bubble phase it runs after, and a tool button press never reaches
				// it at all: BottomArea's own PreviewMouseLeftButtonDown sets Handled, and
				// a handled event does not bubble. The button therefore owns its menu
				// completely, and only a press elsewhere in the toolbars dismisses.
				host.MouseLeftButtonDown += delegate(object sender, MouseButtonEventArgs e)
				{
					if (ViewHelper.BottomArea == null)
					{
						return;
					}

					DependencyObject source = e.OriginalSource as DependencyObject;

					// Belt and braces: the eraser panel's slider does not mark anything
					// handled, and the press that starts a drag lands on it, so it must
					// not be read as a click away from the panel.
					if (BottomArea.IsToolButton(source) || ViewHelper.BottomArea.IsInsideToolPanel(source))
					{
						return;
					}

					ViewHelper.BottomArea.DismissToolMenus();
				};
			}
		}

		/// <summary>
		/// Lays the three merged toolbar containers out along the bottom of the
		/// presentation area: left, centre and right, all on the same baseline.
		///
		/// This used to read five ToolbarPlacement entries from the settings, but the
		/// position controls were removed - the toolbars always sit at the bottom now,
		/// so this is the single place that says so. Each container is one box holding
		/// a toolbar and the panels that grow out of it (the thumbnail panel on the
		/// two sides, the eraser / colour panels in the centre), so the containers get
		/// the edge inset and the toolbars inside them fill their container.
		///
		/// The edge inset is now always zero, so nothing is scaled with the resolution
		/// any more; see GetEdgeInsetForWidth.
		/// </summary>
		public void ApplyToolbarPlacements()
		{
			double inset = this.GetEdgeInset();

			// the three containers: one row, hugging the bottom edge. The toolbars
			// inside them fill the container's width; the panels keep their own
			// alignment inside the same box.
			this.LeftPanelHost.Margin = new Thickness(inset, 0, 0, 0);
			this.RightPanelHost.Margin = new Thickness(0, 0, inset, 0);

			// The thumbnail panel hosts stand directly on top of their toolbar inside
			// the container, growing upward into the space above it. They used to be
			// stretched over the whole of row 0 instead, which left a screen-wide gap
			// under every open panel and meant a long deck was capped at a fixed 470px
			// no matter how much room there was.
			this.LeftThumbnailHost.HorizontalAlignment = HorizontalAlignment.Stretch;
			this.RightThumbnailHost.HorizontalAlignment = HorizontalAlignment.Stretch;

			// ...and exactly as wide as the side toolbar they stand on.
			//
			// Measured, not written down. The toolbar is sized by its own content,
			// which changes with the resolution tier (icon size, font size, number of
			// buttons), so a constant here would be wrong for two tiers out of three -
			// and the mismatch is not cosmetic: an entry wider than the width the
			// ListBox template hands its ScrollViewer gets shaved at the viewport
			// edge, which is how the selection ring ended up drawn on three sides
			// instead of four.
			//
			// The left and right toolbars are mirror images of each other, so one
			// measurement is good for both panels.
			double panelWidth = MainWindow.ToolbarWidth(this.LeftBottomToolbarHost, this.RightBottomToolbarHost);

			// ...but never narrower than a legible entry needs.
			//
			// The floor is well under the width of any of the horizontal side
			// toolbars, so it never applies today; it guards the arithmetic against a
			// toolbar that has not been measured yet reporting something absurd. Every
			// toolbar is 176px or more, against a 90px floor on an entry.
			//
			// The room an entry needs is what one entry costs plus the list's own
			// padding, the scrollbar, and the pixel left against rounding - see
			// MinimumPanelWidth, which takes off the same things that
			// MeasureContentWidth does when it works the entry size out.
			double minimumPanelWidth = SlideThumbnailPanel.MinimumPanelWidth(MainWindow.MinimumSlideThumbnailWidth);
			if (!double.IsNaN(panelWidth) && panelWidth < minimumPanelWidth)
			{
				panelWidth = minimumPanelWidth;
			}

			MainWindow.SetHostWidth(this.LeftThumbnailHost, panelWidth);
			MainWindow.SetHostWidth(this.RightThumbnailHost, panelWidth);
			Log.WriteDebug("Thumbnail hosts: width=" + panelWidth);

			// An open thumbnail panel's height cap follows the tier's toolbar height
			// and the window height, both of which this call is the answer to.
			if (this.IsAnyThumbnailPanelHostOpen())
			{
				double cap = this.ThumbnailPanelCapHeight();
				MainWindow.SetHostHeight(this.LeftThumbnailHost, cap);
				MainWindow.SetHostHeight(this.RightThumbnailHost, cap);
			}

			// The entry size is NOT settled here. It comes from what the panel's own
			// ScrollViewer leaves over, which is known only once the panel has been laid
			// out, and the panel raises ContentWidthChanged when that number moves. See
			// ThumbnailPanel_ContentWidthChanged.
		}

		/// <summary>
		/// The first of these hosts that has really been measured, or NaN.
		/// </summary>
		private static double ToolbarWidth(params FrameworkElement[] hosts)
		{
			foreach (FrameworkElement host in hosts)
			{
				double width = host.ActualWidth;
				if (!double.IsNaN(width) && width > 0.0)
				{
					return width;
				}
			}

			return double.NaN;
		}

		/// <summary>
		/// Writes a host width only when it really changed.
		///
		/// This runs from the size changed handler of the toolbar next to it, and an
		/// assignment of the same number still invalidates the measure pass - so a
		/// plain setter would keep re-measuring for a width that never moved.
		/// </summary>
		private static void SetHostWidth(FrameworkElement host, double width)
		{
			double current = host.Width;
			bool same = double.IsNaN(current)
				? double.IsNaN(width)
				: (!double.IsNaN(width) && Math.Abs(current - width) < 0.01);
			if (!same)
			{
				host.Width = width;
			}
		}

		private static void PinToBottom(FrameworkElement host, HorizontalAlignment horizontal, double inset)
		{
			host.HorizontalAlignment = horizontal;
			host.VerticalAlignment = VerticalAlignment.Bottom;
			host.Margin = new Thickness(0, 0, 0, inset);
		}

		/// <summary>
		/// Writes a host height only when it really changed, for the same reason
		/// SetHostWidth does: this runs from size-driven paths, and assigning the
		/// same number still invalidates the measure pass.
		/// </summary>
		private static void SetHostHeight(FrameworkElement host, double height)
		{
			if (double.IsNaN(height) || height <= 0.0)
			{
				return;
			}

			double current = host.Height;
			if (double.IsNaN(current) || Math.Abs(current - height) > 0.5)
			{
				host.Height = height;
			}
		}

		/// <summary>
		/// How tall an OPEN thumbnail panel's host may get: the panel extends upward
		/// into the space above its toolbar, but only to
		/// <see cref="ViewHelper.PanelExpandPercent"/> of that space. 50 - the
		/// default - means the panel unfolds to half the room it has; the settings
		/// page carries the number, and every open re-reads it, so a change lands on
		/// the next open without a restart.
		///
		/// A floor keeps a nonsense setting from flattening the panel outright, and
		/// the room is measured rather than assumed: the window height minus the
		/// toolbar the panel stands on (the container is one box of exactly those
		/// two parts).
		/// </summary>
		private double ThumbnailPanelCapHeight()
		{
			double toolbarHeight = this.LeftBottomToolbarHost.ActualHeight;
			if (double.IsNaN(toolbarHeight) || toolbarHeight <= 0.0)
			{
				toolbarHeight = this.RightBottomToolbarHost.ActualHeight;
			}
			if (double.IsNaN(toolbarHeight) || toolbarHeight <= 0.0)
			{
				// The tier storyboards settle the strip at 38 / 54 / 90; the middle
				// tier is the answer until one of them has been measured.
				toolbarHeight = 54.0;
			}

			double available = base.ActualHeight - toolbarHeight;
			if (double.IsNaN(available) || available <= 0.0)
			{
				available = 600.0;
			}

			int percent = ViewHelper.PanelExpandPercent;
			double cap = available * Math.Max(5, Math.Min(100, percent)) / 100.0;
			return Math.Max(120.0, cap);
		}

		/// <summary>Edge inset, scaled with the resolution.</summary>
		public static double GetEdgeInsetForWidth(double width)
		{
			// Zero, on purpose.
			//
			// This used to scale with the resolution - 6 / 12 / 36 - so the toolbars
			// would not sit flush against the bezel on a large display. The requirement
			// is the opposite: every control sits on the bottom edge with no gap at all,
			// so the row reads as part of the screen rather than floating above it.
			//
			// The parameter is kept so callers and the resolution tiers do not have to
			// change, and so a future "gap by tier" behaviour is a one-line edit here
			// rather than a change at every call site.
			return 0.0;
		}

		private double GetEdgeInset()
		{
			return MainWindow.GetEdgeInsetForWidth(base.Width);
		}

		// ================= show / hide =================

		/// <summary>All three toolbars float up (used when a full-screen panel closes).</summary>
		public void ShowAllPanels()
		{
			ToolbarAnimation.FloatUp(this.LeftBottomToolbarHost);
			ToolbarAnimation.FloatUp(this.CenterToolbarHost);
			ToolbarAnimation.FloatUp(this.RightBottomToolbarHost);
			// Sides back to full strength; the idle clock decides from here.
			this.SetSideToolbarsDimmed(false);
		}

		/// <summary>
		/// After a page change or a tool switch: fold the open thumbnail panels.
		///
		/// The side toolbars are no longer dimmed from here. The dim is the idle
		/// clock's business now (see the SideToolbarsIdleDim block): a page change
		/// arrives through keyboard or mouse input, which resets that clock, so a
		/// dim tied to page changes would contradict it.
		/// </summary>
		public void HideAllPanels()
		{
			this.HideThumbnailPanel(this.LeftThumbnailPanel);
			this.HideThumbnailPanel(this.RightThumbnailPanel);
		}

		/// <summary>
		/// The thumbnail button's handler, shared by both side toolbars.
		///
		/// All four (left / right, vertical / horizontal) used to carry their own copy
		/// of this, and every copy began by refusing to do anything:
		///
		///     if (count <= 0 || count != PptOperator.Instance.SlidesCount) { log; return; }
		///
		/// The panel was therefore only ever openable in the one state where its
		/// contents already matched a second COM read. Combined with the missing
		/// ItemsSource binding (which pinned Items.Count at 0) that made the button
		/// do nothing at all, with nothing on screen to show that anything had been
		/// pressed.
		///
		/// So the panel is now always opened. A count that disagrees with SlidesCount
		/// is worth knowing about, but it is a log line, not a reason to hide the one
		/// control the user just asked for - and the count often disagrees legitimately,
		/// while the analysis is still running and fills the list in afterwards.
		/// </summary>
		public void ToggleThumbnailPanelFromToolbar(SlideThumbnailPanel panel)
		{
			if (panel == null)
			{
				return;
			}

			int count = panel.SlideListBox.Items.Count;
			int expected = PptOperator.Instance.SlidesCount;
			if (count != expected)
			{
				Log.WriteDebug(string.Format(
					"thumbnail panel opening with {0} items for {1} slides (analysis still running?)",
					count, expected));
			}

			this.ToggleThumbnailPanel(panel);
		}

		/// <summary>
		/// Thumbnail button: opens this panel, closes the other one and dims the side
		/// toolbars; pressing it again closes it.
		/// </summary>
		public void ToggleThumbnailPanel(SlideThumbnailPanel panel)
		{
			if (panel == null)
			{
				return;
			}

			// The state to test is the HOST's visibility, not the panel's. The panel
			// UserControl is never hidden - it stays Visible inside its host for its
			// whole life - and only the host is ever collapsed, by the retraction when
			// the panel closes.
			// Reading panel.Visibility here meant it was always Visible, so every
			// press took the "close it" branch, which then found the host already
			// collapsed and returned: the panel could never be opened at all.
			FrameworkElement host = panel == this.LeftThumbnailPanel ? this.LeftThumbnailHost : this.RightThumbnailHost;
			if (host.Visibility == Visibility.Visible)
			{
				this.HideThumbnailPanel(panel);
				// Closing the panel un-covers the side toolbars: bring them back to
				// full strength right away instead of waiting for the next idle
				// tick half a second out.
				this.SetSideToolbarsDimmed(false);
				return;
			}

			// Opening one panel closes the other, and the side toolbars dim while a
			// thumbnail panel is up so that nothing overlaps the thumbnails. The
			// dim decision is the idle controller's; the panel visibility is one
			// of its inputs, so it is just asked to re-decide here.
			this.HideThumbnailPanel(panel == this.LeftThumbnailPanel ? this.RightThumbnailPanel : this.LeftThumbnailPanel);
			this.UpdateSideToolbarsIdleDimState();

			// The panel EXTENDS upward out of the toolbar it stands on: the host's
			// height grows from zero with its bottom edge pinned, so the toolbar
			// never moves and the panel reads as unfolding out of it. The cap - how
			// much of the room above the toolbar the extension may use - is the
			// PanelExpandPercent setting, default half. The old open was a sideways
			// slide with a fade, which belonged to the days when the panel was a
			// separate box standing at the screen edge.
			ToolbarAnimation.ExtendUp(host, this.ThumbnailPanelCapHeight());
			this.SetThumbnailPanelShown(panel, true);
			this.UpdateHighMaskAfterBeat();

			// Re-apply the showing page's selection every time a panel opens. The
			// list may have been rebuilt since the last page change - the analysis
			// installs a fresh collection, which drops the selection - and without
			// this the first panel opened after the rebuild came up with no ring
			// and no accent number on the current page.
			this.UpdateSlideListBoxIndex(this._currentPageIndex);
			WindowsApi.SetForegroundWindow(PptOperator.Instance.SlideShowWindowIntPtr);
			PptAnalyzer.CurrentShowPosition = this._currentPageIndex;

			// The pipeline already started from the rise-settle timer when the
			// prefetch switch is on, and this is a no-op then. With the switch off
			// this is what starts it - the first open is what asks for the
			// thumbnails - and it also covers a panel opened before the timer got
			// there.
			this.StartThumbnailPipeline();
		}

		private void HideThumbnailPanel(SlideThumbnailPanel panel)
		{
			if (panel == null)
			{
				return;
			}
			FrameworkElement host = panel == this.LeftThumbnailPanel ? this.LeftThumbnailHost : this.RightThumbnailHost;
			if (host.Visibility != Visibility.Visible)
			{
				return;
			}
			this.SetThumbnailPanelShown(panel, false);
			ToolbarAnimation.RetractDown(host, delegate
			{
				host.Visibility = Visibility.Collapsed;
				// Back to auto height, so the next open starts the extension from a
				// clean base and the closed container measures only its toolbar.
				host.Height = double.NaN;
			});
			this.UpdateHighMask();
		}

		/// <summary>
		/// The full-screen mask exists while a thumbnail panel is open, so the first
		/// click anywhere else closes the panel instead of reaching PowerPoint. This
		/// re-decides its visibility from the panels' actual state, and it is called
		/// from every path that opens or closes one - the toggle, the backing press,
		/// a page change, the fold. Without it a panel closed by some other route
		/// left the mask up, and the next click anywhere was swallowed closing
		/// panels that were already gone.
		/// </summary>
		private void UpdateHighMask()
		{
			bool anyOpen = this.IsAnyThumbnailPanelHostOpen();
			this.HighMaskButton.Visibility = anyOpen ? Visibility.Visible : Visibility.Collapsed;
		}

		/// <summary>
		/// The open path's mask beat: the mask goes up one Background-priority pass
		/// after the extension starts, re-decided from the real state. The delay is
		/// inherited from the days when the open ran an animation whose first frame
		/// the mask had to keep out of; the re-decide is what keeps a mask armed by
		/// a fast open-followed-by-close from coming up over closed panels.
		/// </summary>
		private void UpdateHighMaskAfterBeat()
		{
			SyntacticSugar.CurrentDispatcherBeginInvoke(DispatcherPriority.Background, new Action(this.UpdateHighMask));
		}

		private void SetThumbnailPanelShown(SlideThumbnailPanel panel, bool shown)
		{
			if (panel == this.LeftThumbnailPanel)
			{
				this.IsLeftSlideManagerViewShowed = shown;
			}
			else if (panel == this.RightThumbnailPanel)
			{
				this.IsRightSlideManagerViewShowed = shown;
			}
		}

		// ================= folding the side toolbars with the centre bar =================

		/// <summary>
		/// Folds or unfolds the two side toolbars together with the centre bar.
		///
		/// The centre bar keeps a key of its own when it folds (half a bar, press to
		/// bring everything back); the side toolbars have none. They simply sink,
		/// because what they hold - the page control and the thumbnail buttons - is
		/// also in the thumbnail panel, and one key that puts the whole row back is
		/// easier to find than three.
		///
		/// Called by BottomArea, which owns that key. It passes true in the same frame
		/// as the bar's own sink, and false only once the half bar has finished
		/// sinking: the full bar rises on that tick and these two rise with it, or the
		/// two ends of the row would arrive ahead of the middle they belong to.
		/// </summary>
		internal void SetSideToolbarsFolded(bool folded)
		{
			if (this._isSideToolbarsFolded == folded)
			{
				return;
			}
			this._isSideToolbarsFolded = folded;
			Log.WriteDebug(folded ? "side toolbars: folding" : "side toolbars: unfolding");

			FrameworkElement[] sideHosts =
			{
				this.LeftBottomToolbarHost,
				this.RightBottomToolbarHost
			};

			if (folded)
			{
				// A thumbnail panel is opened from the side toolbars, so it goes down
				// with them: left open it would be a panel with no controller and no
				// way back to the row it belongs to.
				this.HideThumbnailPanel(this.LeftThumbnailPanel);
				this.HideThumbnailPanel(this.RightThumbnailPanel);

				foreach (FrameworkElement host in sideHosts)
				{
					ToolbarAnimation.FloatDown(host, null);
				}
				return;
			}

			foreach (FrameworkElement host in sideHosts)
			{
				ToolbarAnimation.FloatUp(host);
			}
		}

		// ================= idle dimming of the side toolbars =================

		private void MainWindow_LocationChanged(object sender, EventArgs e)
		{
			this.ResetPreWindowRect();
		}

		private void MainWindow_SizeChanged(object sender, SizeChangedEventArgs e)
		{
			this.AdjustFontSizeAndStyle();
			this.ApplyToolbarPlacements();
		}

		public void _pptOperatorShowBegin(object sender, EventArgs e)
		{
			SyntacticSugar.TryCatchAction(delegate
			{
				WindowStateHelper.UpdateWindowRect(this);
				SyntacticSugar.CurrentDispatcherInvoke(delegate
				{
					DispatcherTimer releaseTimer = this._releaseTimer;
					if (releaseTimer != null)
					{
						releaseTimer.Stop();
					}

					// The last show's exit sink must not fade this one's overlay out
					// from underneath it. It is only 300ms, but a presentation can
					// begin inside that - and the fade that would follow would take
					// the whole window to zero while this show is starting.
					DispatcherTimer exitSinkTimer = this._exitSinkTimer;
					if (exitSinkTimer != null)
					{
						exitSinkTimer.Stop();
					}
					this.EnsureToolbarsAttached();
					base.Show();
					base.Activate();
					this.ApplyToolbarPlacements();
					this.AdjustFontSizeAndStyle();
					BottomArea bottomArea = ViewHelper.BottomArea;
					if (bottomArea != null)
					{
						bottomArea.InitializeBottomArea();
					}
					this._currentPageIndex = PptOperator.Instance.CurrentShowPosition;
					this.SetPageIndex(this._currentPageIndex);

					// If the list survived from an earlier show, its entries are
					// already there - put the ring and the accent number on the
					// page that is showing now. A fresh analysis re-selects when
					// it installs its collection (see SetListBoxItem).
					this.UpdateSlideListBoxIndex(this._currentPageIndex);

					// The hosts go up INVISIBLE, not at full opacity: the entry
					// animation is what reveals them, and showing them here would put
					// the whole toolbar on screen for a frame before the rise dropped it
					// back down again. SetToolbarsOpacity(1) used to live here.
					//
					// A fold from the last presentation is cleared in the same breath.
					// The side toolbars come back with the others (their hosts are
					// prepared above), and the centre bar is put back to its full width
					// by InitializeBottomArea a few lines up.
					this._isSideToolbarsFolded = false;
					this.SetEntryHostsPrepared(true);

					// And the thumbnail hosts, for a show that began while the last
					// one's exit sink was still carrying them down: collapsed, and
					// with the offset the sink left cleared, or the sideways slide
					// that opens them next would run underneath it.
					this.SettleExitedThumbnailHosts();

					this.IsExiting = false;
					// Each show owns one pipeline start; clearing the flag here is
					// what lets the next rise-settle timer and the next panel open
					// start theirs.
					this._thumbnailPipelineStarted = false;
					base.Opacity = 1.0;
					Log.WriteDebug(string.Format(
						"show begin: windowLoaded={0} toolbarsAttached={1} size={2}x{3}",
						this.IsWindowLoaded, this._toolbarsAttached,
						base.Width, base.Height));
				});

				// Queued at Background - below Render - so it runs after the window has
				// settled and cannot push a frame of the rise out of the way. What it
				// does is arm the rise: the toolbars go on screen at zero opacity and
				// FloatUp starts on the first frame that actually draws them.
				base.Dispatcher.BeginInvoke(
					DispatcherPriority.Background,
					new Action(this.PlayEntryAnimation));

				// And the analysis waits behind the rise - see StartAnalysisAfterEntry,
				// which starts counting from the moment the rise actually starts.
			}, null);
		}

		private void _pptOperatorShowEnd(object sender, EventArgs e)
		{
			this.ShowEnd();
		}

		private void PptOperatorNextSlide(object sender, EventArgs e)
		{
			SyntacticSugar.CurrentDispatcherBeginInvoke(delegate
			{
				if (this.IsTransparent)
				{
					return;
				}
				this.UpdatePageIndex();
			});
		}

		private void HighMaskButton_Click(object sender, MouseButtonEventArgs e)
		{
			SyntacticSugar.TryCatchAction(delegate
			{
				this.HideThumbnailPanel(this.LeftThumbnailPanel);
				this.HideThumbnailPanel(this.RightThumbnailPanel);
				this.IsLeftSlideManagerViewShowed = false;
				this.IsRightSlideManagerViewShowed = false;
				// UpdateHighMask is what collapses the mask: both hide paths above
				// re-decide it, so a fast open-then-close can never leave it standing
				// over closed panels.
				this.UpdateHighMask();
				WindowsApi.SetForegroundWindow(PptOperator.Instance.SlideShowWindowIntPtr);
			}, null);
		}

		// ================= side toolbars: the idle dim =================

		/// <summary>
		/// The side toolbars' idle dim, driven from code instead of the four fixed
		/// storyboards it replaced.
		///
		/// What the storyboards did: dim the side toolbars to a hard-wired 30% six
		/// seconds after the last page change, anchored to page changes because
		/// there was no way to see input that did not land on this window.
		///
		/// What this does instead:
		///   - the dim threshold and the dim target are settings
		///     (ViewHelper.SidebarsIdleSeconds / SidebarsIdleOpacityPercent);
		///   - idle means no input of ANY kind, system-wide. The slideshow window
		///     is PowerPoint's, not ours, so a mouse move over the slides or a
		///     keystroke during the show never produces a WPF event here - but
		///     WindowsApi.SecondsSinceLastInput sees both. Any input anywhere in
		///     the system restores the sides to full strength;
		///   - a thumbnail panel counts as a reason to dim on its own, for as long
		///     as it is open: it overlaps the toolbars, so "the slides are being
		///     browsed" is visibly the case, idle or not;
		///   - the centre toolbar never takes part, and the dim is skipped while
		///     the toolbars are folded off the screen or exiting.
		///
		/// A threshold of 0 (or below) turns the idle dim off; a thumbnail panel
		/// being open still dims, because that is an overlap, not a dim.
		/// </summary>
		private readonly DispatcherTimer _idleDimTimer;

		/// <summary>True while the side hosts are at the dim target. Drives nothing
		/// on its own - it keeps the animator from starting the same animation
		/// again every half second.</summary>
		private bool _sidesDimmed;

		private void SideToolbarsIdleDimTick(object sender, EventArgs e)
		{
			this.UpdateSideToolbarsIdleDimState();
		}

		/// <summary>Re-decides the dim from the current inputs: is a show running,
		/// is a thumbnail panel open, how long since the last user input. Called by
		/// the timer and directly whenever a panel opens or closes.</summary>
		private void UpdateSideToolbarsIdleDimState()
		{
			if (PptOperator.Instance == null || !PptOperator.Instance.IsShowing)
			{
				// Between shows the hosts are parked at their own opacities by the
				// show lifecycle; drop any dim we were holding.
				this.SetSideToolbarsDimmed(false);
				return;
			}
			if (this._isSideToolbarsFolded || this.IsExiting)
			{
				// One thing at a time owns the side toolbars: a fold's sink and an
				// exit's transform are transforms, and an opacity animation on top
				// of them helps nobody see anything.
				return;
			}

			int seconds = ViewHelper.SidebarsIdleSeconds;
			bool idleDim = seconds > 0 && WindowsApi.SecondsSinceLastInput() >= (double)seconds;
			this.SetSideToolbarsDimmed(this.IsAnyThumbnailPanelHostOpen() || idleDim);
		}

		/// <summary>Whether either thumbnail panel is on screen right now.</summary>
		private bool IsAnyThumbnailPanelHostOpen()
		{
			return this.LeftThumbnailHost.Visibility == Visibility.Visible
				|| this.RightThumbnailHost.Visibility == Visibility.Visible;
		}

		/// <summary>Fades the two side hosts to the dim target or back to full
		/// strength. State changes only start an animation; repeated calls that
		/// agree with the state are free.</summary>
		private void SetSideToolbarsDimmed(bool dimmed)
		{
			if (dimmed == this._sidesDimmed)
			{
				return;
			}
			// Only dim from full strength. A host mid-rise (the entry animation
			// still owning its opacity) must not get its clock replaced: dimming
			// waits a tick - half a second - until the rise is done.
			if (dimmed && this.LeftBottomToolbarHost.Opacity < 0.9)
			{
				return;
			}
			this._sidesDimmed = dimmed;

			// The target is the user's "how transparent when idle" number, read as
			// an absolute opacity - 30% means the sides end up at 30% opacity, not
			// 30% of whatever the settings page's other slider left them at. A
			// floor keeps a typo like 0 from making the toolbars invisible.
			double target = dimmed
				? Math.Max(0.05, ViewHelper.SidebarsIdleOpacityPercent / 100.0)
				: 1.0;
			// Dimming can take its time; the way back is quick, because it is a
			// response to the user touching the machine, not an effect.
			TimeSpan duration = dimmed
				? TimeSpan.FromMilliseconds(500)
				: TimeSpan.FromMilliseconds(150);

			UIElement[] hosts =
			{
				this.LeftBottomToolbarHost,
				this.RightBottomToolbarHost
			};
			foreach (UIElement host in hosts)
			{
				DoubleAnimation animation = new DoubleAnimation
				{
					From = host.Opacity,
					To = target,
					Duration = new Duration(duration),
					FillBehavior = FillBehavior.Stop
				};
				// Hold the target as the base value once the animation ends, so the
				// hosts do not pop back to whatever they were before it started.
				host.BeginAnimation(UIElement.OpacityProperty, animation, HandoffBehavior.SnapshotAndReplace);
			}

			if (dimmed)
			{
				// Hold the value: FillBehavior.Stop resets to the base value the
				// moment the clock ends, so the target is written back by hand.
				this.SetSideHostBaseOpacity(target);
			}
			else
			{
				this.SetSideHostBaseOpacity(1.0);
			}
		}

		/// <summary>Writes the two side hosts' base opacity. The animations above
		/// end with FillBehavior.Stop, so the base value has to become the value
		/// the animation was holding, or the hosts snap when the clock runs out.
		/// Called up front: the animation's From reads it anyway.</summary>
		private void SetSideHostBaseOpacity(double value)
		{
			this.LeftBottomToolbarHost.Opacity = value;
			this.RightBottomToolbarHost.Opacity = value;
		}

		// ================= page number / thumbnail sync =================

		public void UpdatePageIndex()
		{
			if (this._isAnalyzing)
			{
				return;
			}
			SyntacticSugar.TryCatchAction(delegate
			{
				this._currentPageIndex = PptOperator.Instance.CurrentShowPosition;
				if (this._currentPageIndex > PptOperator.Instance.SlidesCount)
				{
					return;
				}
				if (this._currentPageIndex <= 0)
				{
					this._currentPageIndex = 1;
				}
				this.SetPageIndex(this._currentPageIndex);
				this.UpdateSlideListBoxIndex(this._currentPageIndex);
			}, null);
		}

		private void UpdateButtonState()
		{
			PptOperator.Instance.UpdatePointerColor();
			// No argument: BottomArea reads the pointer type itself, so that a refused
			// COM call can be told apart from "the pointer is selected". Passing
			// PptOperator.PointerType in flattened both into None.
			ViewHelper.BottomArea.UpdateButtonState();
		}

		private void UpdateWindowOpacity()
		{
			if (this._isAnalyzing)
			{
				return;
			}
			bool pptShowingState = WindowStateHelper.GetPptShowingState(this);
			if (this.IsTransparent && pptShowingState)
			{
				this.UpdatePageIndex();
			}

			// This is window-level opacity: one false reading here takes the whole
			// overlay - toolbars, half bar and all - off the screen for as long as it
			// lasts, which is worth a line in the log whenever it happens.
			double target = (double)(pptShowingState ? 1 : 0);
			if (Math.Abs(base.Opacity - target) > 0.001)
			{
				Log.WriteDebug(string.Format(
					"overlay opacity {0:0.##} -> {1:0.##} (pptOnScreen={2}, isShowing={3})",
					base.Opacity, target, pptShowingState, PptOperator.Instance.IsShowing));
			}
			base.Opacity = target;
		}

		private void UpdateSlideListBoxIndex(int index)
		{
			this.CancelSubscribeSelectionChangedEvent();
			int target = index - 1;
			if (this.LeftThumbnailPanel != null)
			{
				this.SelectSlideInPanel(this.LeftThumbnailPanel, target);
			}
			if (this.RightThumbnailPanel != null)
			{
				this.SelectSlideInPanel(this.RightThumbnailPanel, target);
			}
			this.SubscribeSelectionChangedEvent();
		}

		private void SelectSlideInPanel(SlideThumbnailPanel panel, int index)
		{
			if (panel == null || panel.SlideListBox == null)
			{
				return;
			}
			if (panel.SlideListBox.SelectedIndex == index)
			{
				return;
			}
			panel.SlideListBox.SelectedIndex = index;
			panel.SlideListBox.ScrollIntoView(panel.SlideListBox.SelectedItem);
		}

		private void UpdateGestureAndMouseLineTrackState()
		{
			if (this.IsTransparent || this.IsLeftSlideManagerViewShowed || this.IsRightSlideManagerViewShowed || ViewHelper.BottomArea.IsNeedStopMouseLineTrack)
			{
				MouseHelper.Instance.Stop();
				return;
			}
			MouseHelper.Instance.Start();
		}

		public void HiddenWindow()
		{
			base.Width = 1.0;
			base.Height = 1.0;
			WindowStateHelper.PreWindowRect.Bottom = 1;
			DispatcherTask.Start(100.0, new Action(base.Hide));
		}

		private void AnalyzePpt()
		{
			if (this._isAnalyzing)
			{
				return;
			}
			// The dispatch that lands here can arrive after the show ended: an
			// export pass still in flight when the user pressed Escape would then
			// (re)build the list the exit path is about to strip. Nothing to
			// analyse for, and nothing to draw choices for, when there is no show.
			if (!PptOperator.Instance.IsShowing)
			{
				return;
			}
			this._isAnalyzing = true;
			SyntacticSugar.TryCatchAction(delegate
			{
				string pptFilePath = PptOperator.Instance.PptFilePath;
				List<string> list;
				bool flag = PptAnalyzer.FindAlreadyAnalyzedFiles(pptFilePath, out list);
				if ((this.SlideItems != null && pptFilePath == this._prePptFilePath && flag) || PptOperator.Instance.ShowRangeType == PpSlideShowRangeType.ppShowNamedSlideShow)
				{
					this.DoAfterAnalyzePpt();
					return;
				}
				if (flag)
				{
					this.SetListBoxItem(list);
					this.DoAfterAnalyzePpt();
				}
				else
				{
					// The loading screen is gone; only the initialisation and the
					// scheduling of the follow-up analysis are left.
					this.InitListBoxItem();
					SyntacticSugar.CurrentDispatcherBeginInvoke(new Action(this.DoAfterAnalyzePpt));
				}
				this._prePptFilePath = pptFilePath;
			}, null);
		}

		private void ShowEnd()
		{
			SyntacticSugar.TryCatchAction(delegate
			{
				SyntacticSugar.CurrentDispatcherBeginInvoke(delegate
				{
					// Whatever the entry animation was still waiting for is over, because
					// the show is. Leaving it armed would let a stray frame handler rise
					// the toolbars after the window has gone invisible - and the next
					// presentation would arm a second one next to it.
					this.StopEntryRendering();
					this.StopEntryFrameTimer();

					if (!ConfigHelper.Instance.IsNeedStart() && this.IsTransparent)
					{
						return;
					}

					// Everything on screen leaves together, down through the bottom
					// edge - see SinkEverythingOut. The window's own opacity reaches
					// zero only once that travel is over, on the timer SinkEverythingOut
					// starts, so the fade is no longer what ends the overlay: it is what
					// clears it away after the sink has carried it out of sight.
					this.SinkEverythingOut();

					this.UpdateTimer.Stop();
					MouseHelper.Instance.Stop();
					ViewHelper.BottomArea.ResetButtonState();
					this.IsLeftSlideManagerViewShowed = false;
					this.IsRightSlideManagerViewShowed = false;
					PptAnalyzer.StopAnalyzeAllAsyn();
					this._releaseTimer.Stop();
					this._releaseTimer.Start();
					this.IsExiting = false;
				});
			}, null);
		}

		/// <summary>
		/// How long the exit sink runs before the window itself fades out.
		/// Matches ToolbarAnimation's exit, as every other sink timer here does.
		/// </summary>
		private const int ExitSinkMilliseconds = 300;

		/// <summary>
		/// Fades the window out and settles what the exit sink left behind, or null
		/// while no show is ending.
		///
		/// A timer rather than an animation's Completed, for the reason
		/// <see cref="BottomArea"/> gives for the panel hides: WPF does not raise
		/// Completed when a later animation on the same property replaces this one, and
		/// an overlay left standing after the show has ended is the one outcome that
		/// must not depend on an event arriving. Stopped from show-begin, so a
		/// presentation starting inside the sink cannot have its overlay faded out from
		/// underneath it.
		/// </summary>
		private DispatcherTimer _exitSinkTimer;

		/// <summary>
		/// Takes the whole overlay down through the bottom edge of the window, the way
		/// a fold does, and starts the clock that fades the window out after it.
		///
		/// Show-end used to set the window's opacity to zero outright: the show ended
		/// and the toolbar was simply gone, with no movement to say where it had gone.
		/// This is the exit counterpart of <see cref="RaiseToolbars"/> - the five hosts
		/// sink, an open thumbnail panel sinks WITH them rather than sliding out
		/// sideways, and the tool panels sink through the bar they stand on. One
		/// movement, one duration, everything leaving on the same frame.
		///
		/// The four side hosts are skipped while they are already folded. Begin puts an
		/// element back in its slot before measuring it, so sinking one that is sitting
		/// below the edge would flash it on screen for a frame on its way down a second
		/// time - they are already where this is sending them.
		/// </summary>
		private void SinkEverythingOut()
		{
			// A second ShowEnd while the first sink is still running - the COM event
			// and the "ended unexpectedly" path can both arrive for one show - would
			// restart every travel from the slot, and Begin puts an element back in
			// its slot before measuring it: the row would flash on screen for a frame
			// on its way down a second time. On the way out already means done here.
			if (this._exitSinkTimer != null && this._exitSinkTimer.IsEnabled)
			{
				return;
			}

			Log.WriteDebug("show end: sinking the overlay out");

			// The mask an open thumbnail panel puts over the slide covers the whole
			// window and has nowhere to sink to, so it would simply sit on top of the
			// exit - and swallow the clicks meant for the panel while it plays.
			this.HighMaskButton.Visibility = Visibility.Collapsed;

			if (!this._isSideToolbarsFolded)
			{
				ToolbarAnimation.FloatDown(this.LeftBottomToolbarHost, null);
				ToolbarAnimation.FloatDown(this.RightBottomToolbarHost, null);
			}

			// As a host rather than as a bar: the half bar lives inside this host, so
			// one travel carries whichever of the two halves is on screen. Folded or
			// not, the middle of the row leaves as the one piece it is showing.
			ToolbarAnimation.FloatDown(this.CenterToolbarHost, null);

			// With the row rather than on its own sideways slide-out: an exit is one
			// movement, and the panels stand at the screen edges the row is leaving
			// through anyway. The panel STATE clears here; the hosts themselves are
			// collapsed and their offsets cleared once the travel is over, in
			// StartExitSinkTimer - the next open is a sideways slide, which animates X
			// only and would never clear a vertical offset left under it.
			this.SinkThumbnailPanel(this.LeftThumbnailPanel);
			this.SinkThumbnailPanel(this.RightThumbnailPanel);

			// The colour and eraser panels stand ON the bar, so they have their own
			// travel - the same close animation a normal close plays, only started on
			// this frame with everything else.
			ViewHelper.BottomArea.SinkToolPanelsForExit();

			this.StartExitSinkTimer();
		}

		/// <summary>
		/// Puts a thumbnail panel's host on the exit sink, if that panel is open.
		///
		/// The same test <see cref="HideThumbnailPanel"/> makes - the HOST's visibility,
		/// because the panel itself never hides - and the same state clearing, but the
		/// travel is the row's own sink: on the way out these panels go where
		/// everything else goes, down, instead of sideways.
		/// </summary>
		private void SinkThumbnailPanel(SlideThumbnailPanel panel)
		{
			if (panel == null)
			{
				return;
			}

			FrameworkElement host = panel == this.LeftThumbnailPanel ? this.LeftThumbnailHost : this.RightThumbnailHost;
			if (host.Visibility != Visibility.Visible)
			{
				return;
			}

			this.SetThumbnailPanelShown(panel, false);
			ToolbarAnimation.FloatDown(host, null);
		}

		/// <summary>
		/// Arms the fade-out for when the exit sink has finished.
		/// </summary>
		private void StartExitSinkTimer()
		{
			if (this._exitSinkTimer == null)
			{
				this._exitSinkTimer = new DispatcherTimer
				{
					Interval = TimeSpan.FromMilliseconds(MainWindow.ExitSinkMilliseconds)
				};
				this._exitSinkTimer.Tick += delegate
				{
					this._exitSinkTimer.Stop();
					Log.WriteDebug("show end: sink over, overlay to zero opacity");
					base.Opacity = 0.0;
					this.SettleExitedThumbnailHosts();
				};
			}

			this._exitSinkTimer.Stop();
			this._exitSinkTimer.Start();
		}

		/// <summary>
		/// Collapses the two thumbnail hosts and clears the offsets the exit sink left
		/// in them.
		///
		/// The five toolbar hosts need none of this: show-begin prepares them and the
		/// rise cancels whatever a sink left behind. The thumbnail hosts are opened by
		/// a sideways slide, which animates X only, so a vertical offset left under it
		/// would keep the panel below the edge where nobody could see it. The same
		/// settle runs from show-begin, for a presentation that starts inside the sink.
		/// </summary>
		private void SettleExitedThumbnailHosts()
		{
			MainWindow.SettleExitedThumbnailHost(this.LeftThumbnailHost);
			MainWindow.SettleExitedThumbnailHost(this.RightThumbnailHost);
		}

		private static void SettleExitedThumbnailHost(FrameworkElement host)
		{
			if (host == null)
			{
				return;
			}

			host.Visibility = Visibility.Collapsed;

			// Back to auto height and full opacity: a retraction the exit interrupted
			// leaves its own clock and a partial height behind, and the next open has
			// to extend from a clean base.
			host.BeginAnimation(UIElement.OpacityProperty, null);
			host.Opacity = 1.0;
			host.BeginAnimation(FrameworkElement.HeightProperty, null);
			host.Height = double.NaN;

			TranslateTransform transform = host.RenderTransform as TranslateTransform;
			if (transform != null)
			{
				transform.BeginAnimation(TranslateTransform.XProperty, null);
				transform.BeginAnimation(TranslateTransform.YProperty, null);
				transform.X = 0.0;
				transform.Y = 0.0;
			}
		}

		private void ResetPreWindowRect()
		{
			WindowStateHelper.PreWindowRect = new WindowRect
			{
				Left = (int)base.Left,
				Top = (int)base.Top,
				Right = (int)(base.Left + base.Width),
				Bottom = (int)(base.Top + base.Height)
			};
		}

		/// <summary>
		/// Picks the thumbnail style tier for the current resolution.
		///
		/// Only the styles are dealt with here. The entry size used to be chosen by
		/// this method as well - one hardcoded width per tier - but it is measured
		/// from the side toolbar the panel matches in width, and it follows the panel:
		/// see ApplyToolbarPlacements and <see cref="UpdateSlideThumbnailSize"/>.
		/// </summary>
		private void AdjustFontSizeAndStyle()
		{
			string listStyle = "Style.ThumbnailList1440";
			// The number column follows the same tier as the list style: the
			// number is drawn in the tier's own font. This only plants the tier's
			// three-digit cap; the width that fits the deck on show is worked out
			// in UpdateSlideThumbnailNumberColumn, which runs from
			// UpdateSlideThumbnailSize a few lines below.
			this.SlideThumbnailNumberColumn = MainWindow.ThumbnailNumberColumn1440;
			if (base.Width > 3800)
			{
				listStyle = "Style.ThumbnailList3800";
				this.SlideThumbnailNumberColumn = MainWindow.ThumbnailNumberColumn3800;
			}
			else if (base.Width <= 1440)
			{
				listStyle = "Style.ThumbnailList0";
				this.SlideThumbnailNumberColumn = MainWindow.ThumbnailNumberColumn0;
			}

			if (this.LeftThumbnailPanel != null)
			{
				this.LeftThumbnailPanel.ApplyStyle(listStyle);
			}
			if (this.RightThumbnailPanel != null)
			{
				this.RightThumbnailPanel.ApplyStyle(listStyle);
			}

			// Settle the entry size here as well, not only in ApplyToolbarPlacements.
			//
			// The tier styles differ in their entry HEIGHT as well as their font size,
			// and the panel's own width does not change when the tier does - so
			// switching tiers is one of the few things that can move the height without
			// moving the width. Leaving it to the placement would leave the entries a
			// frame behind the style that was just applied to them.
			this.UpdateSlideThumbnailSize();
		}

		/// <summary>
		/// Floor for the entry width. Below this a thumbnail is too small to recognise
		/// at all, and the number beside it stops being legible.
		/// </summary>
		private const double MinimumSlideThumbnailWidth = 90.0;

		/// <summary>
		/// Cap on the page-number column per tier: room for three digits of the
		/// tier's number font (14 / 18 / 30) plus the gap to the image. A deck's
		/// real column can be narrower - see UpdateSlideThumbnailNumberColumn -
		/// but never wider, so this is also what the entry templates' fallbacks
		/// and the property metadata are written for.
		/// </summary>
		private const double ThumbnailNumberColumn0 = 26.0;

		private const double ThumbnailNumberColumn1440 = 36.0;

		private const double ThumbnailNumberColumn3800 = 60.0;

		/// <summary>
		/// Breathing room between the page number and the thumbnail image, in
		/// pixels. The entry templates carry it as the IndexText margin on both
		/// sides (3 on the left panel, and the right panel's trigger mirrors it
		/// to the other edge), and the number column adds the same amount on top
		/// of its digits so the right-aligned number lands this far from the
		/// picture. The two copies have to agree.
		/// </summary>
		private const double ThumbnailNumberGap = 3.0;

		/// <summary>Ceiling for the entry width, so a 4K panel does not run off the screen.</summary>
		private const double MaximumSlideThumbnailWidth = 400.0;

		/// <summary>
		/// Sizes the page-number column to the deck that is actually showing:
		/// the tier's number font, times the digits the page count really needs,
		/// plus the gap to the image - capped at the tier's three-digit constant.
		///
		/// The cap is what a twenty-odd-slide deck used to be given: holding
		/// three digits open for it left a wide dead strip to the left of every
		/// entry, since the number itself stands right-aligned against the image.
		/// A two-digit deck now gets a column that hugs its own numbers.
		///
		/// The 0.62 is a safe overestimate of a digit's advance in the fonts this
		/// app can end up with (Segoe UI and YaHei UI both run near 0.55em): a
		/// hair too wide costs a few dead pixels, too narrow would push the
		/// leading digit of a three-digit deck out of the column.
		///
		/// Before a deck is known - no slides, or nothing showing - it keeps the
		/// cap, which is also the dependency property's default.
		/// </summary>
		private void UpdateSlideThumbnailNumberColumn()
		{
			double fontSize = 18.0;
			double cap = MainWindow.ThumbnailNumberColumn1440;
			if (base.Width > 3800)
			{
				fontSize = 30.0;
				cap = MainWindow.ThumbnailNumberColumn3800;
			}
			else if (base.Width <= 1440)
			{
				fontSize = 14.0;
				cap = MainWindow.ThumbnailNumberColumn0;
			}

			int slides = 0;
			PptOperator pptOperator = PptOperator.Instance;
			if (pptOperator != null)
			{
				slides = pptOperator.SlidesCount;
			}

			// Three digits until a deck says otherwise - what the cap is sized
			// for, and the safe answer while nothing is showing.
			int digits = 3;
			if (slides >= 1)
			{
				digits = Math.Min(3, Math.Max(1, (int)Math.Floor(Math.Log10((double)slides)) + 1));
			}

			double column = Math.Min(cap, Math.Ceiling(digits * fontSize * 0.62) + MainWindow.ThumbnailNumberGap);
			if (Math.Abs(this.SlideThumbnailNumberColumn - column) > 0.5)
			{
				this.SlideThumbnailNumberColumn = column;
			}
		}

		/// <summary>
		/// Size of one thumbnail entry: the width the panel reports as available
		/// (its own width, less the list's padding and the scrollbar), and a height
		/// that matches the showing deck's own aspect ratio.
		///
		/// Both are computed rather than written down.
		///
		/// The width is derived from the panel, which MainWindow has just made as
		/// wide as the side toolbar; a fixed number per tier would be wrong for any
		/// screen where that toolbar did not come out at exactly the width the number
		/// was written for, and an entry even slightly wider than the panel is cut off
		/// by the ScrollViewer - a shaved left or right edge on a selected entry is
		/// exactly what a ring on three sides looks like. Hence the floor to whole
		/// pixels: the entry also has SnapsToDevicePixels, and a fractional width
		/// turns into a shaved edge there as well.
		///
		/// The height has to be computed for the same reason from the other end: the
		/// entry templates used to carry a fixed Height and the exported images carry
		/// the deck's real ratio, so any fixed number is wrong for every deck that is
		/// not that ratio and Image Stretch="Fill" then squashes or stretches every
		/// thumbnail to fit it.
		/// </summary>
		private void UpdateSlideThumbnailSize()
		{
			// The number column follows the deck before anything is measured
			// from the panels: the image width below is the entry minus this
			// column, so the two have to be worked out together.
			this.UpdateSlideThumbnailNumberColumn();

			// The panel reports the width an entry may use, and it has already taken off
			// its own padding and the scrollbar. Floor to whole pixels: an entry on a
			// fractional width is rounded by the ScrollViewer against the viewport, and
			// that is what shaves the last pixel off the right edge of the selection ring.
			//
			// Until a panel has reported one, the dependency properties keep their
			// defaults - which are also the fallbacks the entry templates declare - so
			// the first frame draws at the middle tier's size rather than at nothing.
			double width = double.NaN;
			if (this.LeftThumbnailPanel != null)
			{
				width = this.LeftThumbnailPanel.ContentWidth;
			}
			if ((double.IsNaN(width) || width <= 0.0) && this.RightThumbnailPanel != null)
			{
				width = this.RightThumbnailPanel.ContentWidth;
			}
			if (double.IsNaN(width) || width <= 0.0)
			{
				return;
			}

			width = Math.Floor(width);
			if (width < MainWindow.MinimumSlideThumbnailWidth)
			{
				width = MainWindow.MinimumSlideThumbnailWidth;
			}
			else if (width > MainWindow.MaximumSlideThumbnailWidth)
			{
				width = MainWindow.MaximumSlideThumbnailWidth;
			}

			double aspect = PptOperator.FallbackSlideAspect;
			PptOperator pptOperator = PptOperator.Instance;
			if (pptOperator != null)
			{
				// The one COM read this method does. It cannot throw: ComLate returns
				// a fallback rather than propagating, so a closed presentation or a
				// product that will not answer leaves 16:9 in place.
				double reported = pptOperator.SlideAspectRatio;
				if (!double.IsNaN(reported) && reported > 0.0)
				{
					aspect = reported;
				}
			}

			// Rounded so a fractional height cannot leave half a pixel of white under
			// the ring, and floored at 1 so a refused ratio cannot collapse an entry.
			double height = Math.Round(width / aspect);
			if (height < 1.0)
			{
				height = 1.0;
			}

			// The image itself is the entry minus the number column, and its height
			// comes from its own width over the same ratio - the number stands beside
			// the image now, and the pair still has to add up to the entry width the
			// panel measured, without stretching the picture to fill the shortfall.
			double imageWidth = width - this.SlideThumbnailNumberColumn;
			if (imageWidth < 1.0)
			{
				imageWidth = 1.0;
			}

			double imageHeight = Math.Round(imageWidth / aspect);
			if (imageHeight < 1.0)
			{
				imageHeight = 1.0;
			}

			// Both are only written when they changed: this runs on every resize, and
			// each write invalidates the measure of every entry in both lists.
			bool changed = false;
			if (Math.Abs(this.SlideThumbnailWidth - width) > 0.5)
			{
				this.SlideThumbnailWidth = width;
				changed = true;
			}
			if (Math.Abs(this.SlideThumbnailHeight - height) > 0.5)
			{
				this.SlideThumbnailHeight = height;
				changed = true;
			}
			if (Math.Abs(this.SlideThumbnailImageWidth - imageWidth) > 0.5)
			{
				this.SlideThumbnailImageWidth = imageWidth;
				changed = true;
			}
			if (Math.Abs(this.SlideThumbnailImageHeight - imageHeight) > 0.5)
			{
				this.SlideThumbnailImageHeight = imageHeight;
				changed = true;
			}
			if (changed)
			{
				Log.WriteDebug("Thumbnail size: entry=" + width + " numberColumn=" + this.SlideThumbnailNumberColumn + " image=" + imageWidth + "x" + imageHeight);
			}
		}

		/// <summary>
		/// Width of one thumbnail image, bound by Style.ThumbnailItem* in
		/// Style_\ToolbarStyle.xaml. Follows the side toolbar the panel is as wide as,
		/// so it changes with the resolution tier on its own rather than because a
		/// tier table says so. The default is the middle tier, which is also the
		/// FallbackValue the entry templates carry.
		/// </summary>
		public double SlideThumbnailWidth
		{
			get
			{
				return (double)base.GetValue(MainWindow.SlideThumbnailWidthProperty);
			}
			set
			{
				base.SetValue(MainWindow.SlideThumbnailWidthProperty, value);
			}
		}

		/// <summary>
		/// Height of one thumbnail entry, bound by Style.ThumbnailItem* in
		/// Style_\ToolbarStyle.xaml. <see cref="SlideThumbnailWidth"/> divided by the
		/// showing deck's aspect ratio; the default is 16:9 at the middle tier's width.
		/// </summary>
		public double SlideThumbnailHeight
		{
			get
			{
				return (double)base.GetValue(MainWindow.SlideThumbnailHeightProperty);
			}
			set
			{
				base.SetValue(MainWindow.SlideThumbnailHeightProperty, value);
			}
		}

		/// <summary>
		/// Width of the page-number column beside each thumbnail, bound by the
		/// entry templates in Style_\ToolbarStyle.xaml. One value per tier, set
		/// by <see cref="AdjustFontSizeAndStyle"/> next to the list style, so the
		/// column matches the font the numbers are drawn in.
		/// </summary>
		public double SlideThumbnailNumberColumn
		{
			get
			{
				return (double)base.GetValue(MainWindow.SlideThumbnailNumberColumnProperty);
			}
			set
			{
				base.SetValue(MainWindow.SlideThumbnailNumberColumnProperty, value);
			}
		}

		/// <summary>
		/// Width of the thumbnail image itself: the entry width minus the number
		/// column, so image and number add up to exactly the entry width the panel
		/// measured. Bound by the entry templates in Style_\ToolbarStyle.xaml.
		/// </summary>
		public double SlideThumbnailImageWidth
		{
			get
			{
				return (double)base.GetValue(MainWindow.SlideThumbnailImageWidthProperty);
			}
			set
			{
				base.SetValue(MainWindow.SlideThumbnailImageWidthProperty, value);
			}
		}

		/// <summary>
		/// Height of the thumbnail image itself, from the image's own width over
		/// the deck's aspect ratio - the image keeps its shape now that the number
		/// column has taken its share of the entry width. Bound by the entry
		/// templates in Style_\ToolbarStyle.xaml.
		/// </summary>
		public double SlideThumbnailImageHeight
		{
			get
			{
				return (double)base.GetValue(MainWindow.SlideThumbnailImageHeightProperty);
			}
			set
			{
				base.SetValue(MainWindow.SlideThumbnailImageHeightProperty, value);
			}
		}

		private void DoAfterAnalyzePpt()
		{
			SyntacticSugar.TryCatchAction(delegate
			{
				this.UpdateTimer.Start();
				this._isAnalyzing = false;
				MouseHelper.Instance.Start();
				WindowsApi.SetForegroundWindow(PptOperator.Instance.SlideShowWindowIntPtr);
			}, null);
		}

		private void SubscribeSelectionChangedEvent()
		{
			if (this.LeftThumbnailPanel != null)
			{
				this.LeftThumbnailPanel.SlideListBox.SelectionChanged += this.SlideListBox_SelectionChanged;
			}
			if (this.RightThumbnailPanel != null)
			{
				this.RightThumbnailPanel.SlideListBox.SelectionChanged += this.SlideListBox_SelectionChanged;
			}
		}

		private void CancelSubscribeSelectionChangedEvent()
		{
			if (this.LeftThumbnailPanel != null)
			{
				this.LeftThumbnailPanel.SlideListBox.SelectionChanged -= this.SlideListBox_SelectionChanged;
			}
			if (this.RightThumbnailPanel != null)
			{
				this.RightThumbnailPanel.SlideListBox.SelectionChanged -= this.SlideListBox_SelectionChanged;
			}
		}

		/// <summary>Overall opacity of the three toolbars (1 = fully visible).</summary>
		private void SetToolbarsOpacity(double value)
		{
			this.LeftBottomToolbarHost.Opacity = value;
			this.CenterToolbarHost.Opacity = value;
			this.RightBottomToolbarHost.Opacity = value;
		}

		private void SetPageIndex(int index)
		{
			if (index <= 0)
			{
				index = 1;
			}
			if (PptOperator.Instance.ShowRangeType == PpSlideShowRangeType.ppShowSlideRange)
			{
				index += PptOperator.Instance.StartingSlide - 1;
			}
			string text = ((PptOperator.Instance.ShowRangeType == PpSlideShowRangeType.ppShowNamedSlideShow) ? string.Format("{0}", index) : string.Format("{0}/{1}", index, PptOperator.Instance.SlidesCount));
			ViewHelper.LeftBottomArea.LeftSlideIndexTextBlock.Text = text;
			ViewHelper.RightBottomArea.RightSlideIndexTextBlock.Text = text;
		}

		private void InitListBoxItem()
		{
			string[] array = new string[PptOperator.Instance.SlidesCount];
			foreach (KeyValuePair<int, string> keyValuePair in PptAnalyzer.AnalyzedIndexAndThumbnailFilePathDictionary)
			{
				array[keyValuePair.Key - 1] = keyValuePair.Value;
			}
			this.SetListBoxItem(array.ToList<string>());
		}

		private void SetListBoxItem(List<string> files)
		{
			if (files == null || !files.Any<string>())
			{
				return;
			}
			this.CancelSubscribeSelectionChangedEvent();

			// A new generation invalidates every decode that is still in flight:
			// results landing for a list that no longer exists are dropped at
			// dispatch time, and the queue is drained so the worker does not keep
			// decoding for a list nobody is showing.
			this.InvalidateThumbnailDecodes();

			this.SlideItems = new ObservableCollection<SlideItem>();
			if (PptOperator.Instance.ShowRangeType == PpSlideShowRangeType.ppShowAll)
			{
				int num = 1;
				foreach (string text in files)
				{
					this.CreateSlideItem(num++, text);
				}
			}
			if (PptOperator.Instance.ShowRangeType == PpSlideShowRangeType.ppShowSlideRange)
			{
				for (int i = PptOperator.Instance.StartingSlide; i <= PptOperator.Instance.EndingSlide; i++)
				{
					this.CreateSlideItem(i, files[i - 1]);
				}
			}
			this.SubscribeSelectionChangedEvent();

			// A fresh collection has no selection - reassigning ItemsSource drops
			// it - so the page that is showing has to be put back on the new list,
			// or the first panel opened after the rebuild would come up with no
			// ring and no accent number.
			this.UpdateSlideListBoxIndex(this._currentPageIndex);
		}

		public void UpdateListBoxItem(List<string> files)
		{
			// The release timer strips the bitmaps shortly after the show ends. A
			// late batch from the export thread landing after that would rebuild
			// picture entries the release was meant to empty - and nothing else
			// would ever release them again, because the analysis is over and
			// the release timer has already run. A rebuild has no audience
			// either: both thumbnail panels are heading off screen by then.
			if (this.SlideItems == null || !PptOperator.Instance.IsShowing)
			{
				return;
			}
			for (int i = 0; i < this.SlideItems.Count; i++)
			{
				SlideItem item = this.SlideItems[i];
				if (files[i] != null && item.IsPptThumbnail != "True" && !item.DecodeQueued)
				{
					this.QueueThumbnailDecode(item, files[i]);
				}
			}
		}

		// ================= background thumbnail decoding =================

		/// <summary>
		/// One pending decode. The entry width is read HERE, on the UI thread, when
		/// the work is queued - the decode width depends on dependency properties
		/// (SlideThumbnailWidth / SlideThumbnailNumberColumn) that belong to the
		/// window, and a worker thread must not read them.
		/// </summary>
		private sealed class ThumbnailDecodeWork
		{
			public SlideItem Item;
			public string FilePath;
			public int DecodeWidth;
			public int Generation;
		}

		/// <summary>The decode queue and its lock. One worker drains it.</summary>
		private readonly object _thumbnailDecodeGate = new object();

		private readonly Queue<ThumbnailDecodeWork> _thumbnailDecodeQueue = new Queue<ThumbnailDecodeWork>();

		/// <summary>True while the worker task is alive.</summary>
		private bool _thumbnailDecodeRunning;

		/// <summary>
		/// Bumps the generation and drops everything still queued. Called when the
		/// list is rebuilt and again when the release timer empties it: a show that
		/// ended must not leave a worker decoding five hundred pictures nobody
		/// will ever see.
		/// </summary>
		private void InvalidateThumbnailDecodes()
		{
			lock (this._thumbnailDecodeGate)
			{
				this._thumbnailGeneration++;
				this._thumbnailDecodeQueue.Clear();
			}
		}

		/// <summary>
		/// Bumped every time the list is rebuilt or released. A decode result whose
		/// generation no longer matches belongs to a list nobody is showing, and is
		/// dropped instead of being painted into it.
		/// </summary>
		private int _thumbnailGeneration;

		/// <summary>
		/// Hands one thumbnail to the background decoder.
		///
		/// The entry keeps IsPptThumbnail="False" - the ProgressRing placeholder -
		/// until its picture really lands, so a slow decode reads as "loading"
		/// rather than as a hole in the list.
		/// </summary>
		private void QueueThumbnailDecode(SlideItem item, string filePath)
		{
			if (item == null || string.IsNullOrEmpty(filePath) || item.DecodeQueued)
			{
				return;
			}
			item.DecodeQueued = true;

			// The entry box is the slide thumbnail width minus its number column;
			// twice that, floored at a size that keeps a one-slide deck from
			// decoding a two-pixel blur, capped so a very wide tier cannot blow the
			// budget the cap exists to keep. Read here, on the UI thread - see
			// ThumbnailDecodeWork. The 480 floor covers the moment before any
			// measurement has run and the properties still read NaN.
			double entryWidth = this.SlideThumbnailWidth - this.SlideThumbnailNumberColumn;
			if (double.IsNaN(entryWidth) || entryWidth <= 0.0)
			{
				entryWidth = 240.0;
			}
			int decodeWidth = (int)Math.Min(768.0, Math.Ceiling(Math.Max(240.0, 2.0 * entryWidth)));

			lock (this._thumbnailDecodeGate)
			{
				this._thumbnailDecodeQueue.Enqueue(new ThumbnailDecodeWork
				{
					Item = item,
					FilePath = filePath,
					DecodeWidth = decodeWidth,
					Generation = this._thumbnailGeneration
				});
			}

			this.EnsureThumbnailDecodeWorker();
		}

		/// <summary>Starts the single worker task if it is not already running.</summary>
		private void EnsureThumbnailDecodeWorker()
		{
			if (this._thumbnailDecodeRunning)
			{
				return;
			}
			this._thumbnailDecodeRunning = true;
			System.Threading.Tasks.Task.Run(new Action(this.ThumbnailDecodeWorkerLoop));
		}

		/// <summary>
		/// Drains the decode queue one file at a time, on a thread pool thread.
		///
		/// This is the other half of the "too many thumbnails" fix (the first half
		/// is list virtualization): decoding used to run inline on the UI thread,
		/// one BeginInit/EndInit pass per slide for the WHOLE deck in a single
		/// layout burst, and a few hundred slides held the overlay frozen for
		/// seconds. Here each decode is a few milliseconds on a worker, and the
		/// results are marshalled back at Background priority so they can never
		/// preempt a frame of an animation.
		///
		/// BitmapImage is built and frozen entirely on the worker: a frozen image
		/// has no dispatcher ties, so assigning it from the dispatched callback is
		/// free, and its native pixels can be reclaimed the moment no SlideItem
		/// references it.
		/// </summary>
		private void ThumbnailDecodeWorkerLoop()
		{
			while (true)
			{
				ThumbnailDecodeWork work;
				lock (this._thumbnailDecodeGate)
				{
					if (this._thumbnailDecodeQueue.Count == 0)
					{
						this._thumbnailDecodeRunning = false;
						return;
					}
					work = this._thumbnailDecodeQueue.Dequeue();
				}

				BitmapImage image = MainWindow.DecodeThumbnailFile(work.FilePath, work.DecodeWidth);

				SyntacticSugar.CurrentDispatcherBeginInvoke(DispatcherPriority.Background, new Action(delegate
				{
					// A generation that has moved on means this list was rebuilt or
					// released while the decode was in flight. The entry - and the
					// collection holding it - are no longer on screen; drop the
					// result and let it be collected.
					if (work.Generation != this._thumbnailGeneration)
					{
						return;
					}

					work.Item.BitmapImage = image;
					work.Item.IsPptThumbnail = "True";
				}));
			}
		}

		/// <summary>
		/// Decodes one thumbnail from disk at the given pixel width.
		///
		/// The files PowerPoint exports are full slide frames; decoded whole, one
		/// is several megabytes of pixels for a box a hundred or so DIPs across.
		/// DecodePixelWidth only ever downscales, so every image is decoded to
		/// twice the entry box - enough to stay sharp through a width change, and
		/// a fraction of the footprint.
		///
		/// OnLoad releases the file handle at decode time rather than holding the
		/// backing file open until the app exits, and the result is frozen so it
		/// can cross threads.
		///
		/// Runs on the worker thread; the caller reads the width off the UI thread
		/// when the work is queued (see QueueThumbnailDecode).
		/// </summary>
		private static BitmapImage DecodeThumbnailFile(string filePath, int decodeWidth)
		{
			try
			{
				BitmapImage image = new BitmapImage();
				image.BeginInit();
				image.DecodePixelWidth = decodeWidth;
				image.CacheOption = BitmapCacheOption.OnLoad;
				image.UriSource = new Uri(filePath);
				image.EndInit();
				image.Freeze();
				return image;
			}
			catch (Exception ex)
			{
				// A file that vanished between export and decode (or a half-written
				// one) must not take the worker down: the entry keeps its ring and
				// the next analysis batch re-queues it.
				Log.WriteDebug("thumbnail decode failed: " + ex.Message);
				return null;
			}
		}

		private void CreateSlideItem(int index, string filePath)
		{
			// The bitmap is not decoded here any more. The entry is created with the
			// loading placeholder and the file is handed to the background decode
			// queue; the picture arrives through a dispatched callback. See the
			// background decoding block for why.
			SlideItem slideItem = new SlideItem
			{
				Index = index,
				IsPptThumbnail = "False"
			};
			this.SlideItems.Add(slideItem);

			if (!string.IsNullOrEmpty(filePath))
			{
				this.QueueThumbnailDecode(slideItem, filePath);
			}
		}

		private void UpdateTimerTick(object sender, EventArgs e)
		{
			if (this.IsExiting || !this.IsNeedUpdateTimer || !PptOperator.Instance.IsShowing)
			{
				return;
			}
			SyntacticSugar.TryCatchAction(delegate
			{
				if (!this.IsNeedUpdateTimer)
				{
					return;
				}
				this.UpdateButtonState();
				if (!this.IsNeedUpdateTimer)
				{
					return;
				}
				this.UpdateWindowOpacity();
				this.UpdateGestureAndMouseLineTrackState();
				WindowStateHelper.UpdateWindowRect(this);
				if (base.Opacity > 0.0)
				{
					WindowStateHelper.MakeAppAbovePpt(this);
				}
			}, null);
		}

		private void MainWindow_KeyDown(object sender, KeyEventArgs e)
		{
			// App.StartProcess() assigns PptOperator.Instance, so it is not null in the
			// normal flow; the guard keeps an unlucky key press off the COM objects.
			PptOperator pptOperator = PptOperator.Instance;
			if (pptOperator == null)
			{
				return;
			}
			if (e.Key == Key.Escape)
			{
				// Same route as the on-screen exit button and the tray menu, so the
				// two-stage whiteboard exit and the IsExiting flag stay consistent.
				BottomArea bottomArea = ViewHelper.BottomArea;
				if (bottomArea != null)
				{
					bottomArea.ExitApplication();
				}
				else
				{
					pptOperator.Exit();
				}
				e.Handled = true;
				return;
			}
			if (e.Key == Key.Prior || e.Key == Key.Left || e.Key == Key.Up)
			{
				pptOperator.PreviousPage();
			}
			if (e.Key == Key.Next || e.Key == Key.Right || e.Key == Key.Down)
			{
				pptOperator.NextPage();
			}
		}

		private void SlideListBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
		{
			SyntacticSugar.TryCatchAction(delegate
			{
				ListBox listBox = sender as ListBox;
				if (listBox == null)
				{
					return;
				}
				int num = listBox.SelectedIndex + 1;
				if (num <= 0)
				{
					return;
				}
				this.SetPageIndex(num);
				PptOperator.Instance.GotoSlide(num);
			}, null);
		}

		/// <summary>
		/// A panel has settled on the width one entry may use.
		///
		/// Fired from the panel's own SizeChanged, i.e. from inside a layout pass, and
		/// it re-measures every entry in both lists - so it must not fire for a width
		/// that did not really change. The panel checks that before raising it; see
		/// SlideThumbnailPanel.UpdateContentWidth.
		/// </summary>
		private void ThumbnailPanel_ContentWidthChanged()
		{
			SyntacticSugar.TryCatchAction(delegate
			{
				this.UpdateSlideThumbnailSize();
			}, null);
		}

		/// <summary>
		/// A thumbnail or a page number was clicked.
		///
		/// Only the slide that is already showing reaches this: a click on any other
		/// entry changes the selection, and SelectionChanged does the rest. But a click
		/// on the current one changes nothing about the selection and so raises nothing,
		/// and "click the slide I am already on to bring it back" is a reasonable thing
		/// for a user to do after an accidental drag in PowerPoint - so it is answered
		/// here rather than dropped.
		/// </summary>
		private void ThumbnailPanel_SlideRequested(int slideNumber)
		{
			SyntacticSugar.TryCatchAction(delegate
			{
				if (slideNumber <= 0)
				{
					return;
				}
				this.SetPageIndex(slideNumber);
				PptOperator.Instance.GotoSlide(slideNumber);
			}, null);
		}

		private void ReleaseTimerTick(object sender, EventArgs e)
		{
			SyntacticSugar.TryCatchAction(delegate
			{
				this._releaseTimer.Stop();
				// Kill any decode still queued for the show that just ended, before
				// the entries themselves go: a worker chewing through a finished
				// deck's files is work nobody benefits from.
				this.InvalidateThumbnailDecodes();
				this.ReleaseThumbnailImages();
				this.CancelSubscribeSelectionChangedEvent();
				this.SlideItems = null;
				this.SubscribeSelectionChangedEvent();
				GarbageCollection.Collect();
				Log.WriteDebug("release tick: thumbnail list cleared, bitmaps collectible");
			},
			// The window is hidden in the finally action, not in the try block.
			//
			// It used to be the second-to-last line of the try, and it never ran: the
			// line above it builds a 1x1 placeholder bitmap, writing it to disk first
			// and then loading it back. Either half can throw (the folder is wiped at
			// start-up by AppPath.ClearTempFolder, so the write races its recreation;
			// a share violation or a read-only path does the same), and one throw was
			// enough to skip everything below - including the hide. The overlay was
			// then left on screen at zero opacity after every presentation, which is
			// what "the window does not hide itself when the show ends" was.
			//
			// Hiding the window is the one thing that must not depend on the memory
			// cleanup succeeding, so it is the one thing done unconditionally.
			delegate
			{
				this.HiddenWindow();
			});
		}

		/// <summary>
		/// Drops every thumbnail's picture, so the decoded bitmaps can be
		/// collected. This used to swap in a shared 1x1 placeholder written to
		/// disk first and read back after - which is also everything that could
		/// throw - but a null image does the same job without a file, a lock or
		/// an exception, and the list itself is taken away right after this by
		/// the release tick that called it.
		/// </summary>
		private void ReleaseThumbnailImages()
		{
			try
			{
				if (this.SlideItems == null || !this.SlideItems.Any<SlideItem>())
				{
					return;
				}

				foreach (SlideItem slideItem in this.SlideItems)
				{
					slideItem.BitmapImage = null;
				}
			}
			catch (Exception ex)
			{
				Log.WriteDebug("ReleaseThumbnailImages: " + ex.GetType().Name + ": " + ex.Message);
			}
		}

		private void QrGrid_OnMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
		{
			this.QrImage.Visibility = Visibility.Collapsed;
			this.QrGrid.Visibility = Visibility.Collapsed;
		}

		public ObservableCollection<SlideItem> SlideItems
		{
			get
			{
				return (ObservableCollection<SlideItem>)base.GetValue(MainWindow.SlideItemsProperty);
			}
			set
			{
				base.SetValue(MainWindow.SlideItemsProperty, value);
			}
		}

		private Gesture _gesture;
		private bool _isAnalyzing;
		private int _currentPageIndex;
		private string _prePptFilePath;

		private static readonly int TimerSpan = 300;

		/// <summary>
		/// How long after the show ends the release tick runs. Used to be six
		/// seconds, which read as "the list never clears itself": the panels are
		/// already off screen, and a second is more than the exit sink needs -
		/// the thumbnails, their bitmaps and the whole entry list are gone a
		/// heartbeat after leaving the show.
		/// </summary>
		private static readonly int ReleaseTimerSpan = 1000;

		/// <summary>
		/// How long the entry animation waits for a rendered frame before starting
		/// anyway, so a window that never presents one cannot leave the toolbars at
		/// zero opacity. See MainWindow.StartEntryAnimationOnFirstFrame.
		/// </summary>
		private const int EntryAnimationFallbackMilliseconds = 1000;

		/// <summary>
		/// How long the thumbnail analysis waits after the rise starts, so the 0.5
		/// second rise owns the render loop. See StartAnalysisAfterEntry.
		/// </summary>
		private const int EntryRiseSettleMilliseconds = 700;

		private readonly DispatcherTimer _releaseTimer;

		public static readonly DependencyProperty SlideItemsProperty = DependencyProperty.Register("SlideItems", typeof(ObservableCollection<SlideItem>), typeof(MainWindow), new PropertyMetadata(null));

		/// <summary>
		/// Backing store for <see cref="SlideThumbnailWidth"/>. 190 is the middle
		/// tier, which is what the entries fell back to before anything was measured.
		/// </summary>
		public static readonly DependencyProperty SlideThumbnailWidthProperty =
			DependencyProperty.Register("SlideThumbnailWidth", typeof(double),
				typeof(MainWindow), new PropertyMetadata(190.0));

		/// <summary>
		/// Backing store for <see cref="SlideThumbnailHeight"/>. 107 is 190 at 16:9,
		/// rounded - again the middle tier.
		/// </summary>
		public static readonly DependencyProperty SlideThumbnailHeightProperty =
			DependencyProperty.Register("SlideThumbnailHeight", typeof(double),
				typeof(MainWindow), new PropertyMetadata(107.0));

		/// <summary>
		/// Backing store for <see cref="SlideThumbnailNumberColumn"/>. 36 is the
		/// middle tier's three-digit cap, and the value in force before a deck
		/// narrows it - see UpdateSlideThumbnailNumberColumn.
		/// </summary>
		public static readonly DependencyProperty SlideThumbnailNumberColumnProperty =
			DependencyProperty.Register("SlideThumbnailNumberColumn", typeof(double),
				typeof(MainWindow), new PropertyMetadata(36.0));

		/// <summary>
		/// Backing store for <see cref="SlideThumbnailImageWidth"/>. 154 is the
		/// middle tier's 190 minus that 36.
		/// </summary>
		public static readonly DependencyProperty SlideThumbnailImageWidthProperty =
			DependencyProperty.Register("SlideThumbnailImageWidth", typeof(double),
				typeof(MainWindow), new PropertyMetadata(154.0));

		/// <summary>
		/// Backing store for <see cref="SlideThumbnailImageHeight"/>. 87 is 154
		/// at 16:9 - the middle tier again, like the two properties above it.
		/// </summary>
		public static readonly DependencyProperty SlideThumbnailImageHeightProperty =
			DependencyProperty.Register("SlideThumbnailImageHeight", typeof(double),
				typeof(MainWindow), new PropertyMetadata(87.0));
	}
}
