using System;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Animation;

namespace SimplePPSX
{
	/// <summary>
	/// The movement animations of the toolbars, their tool panels and the thumbnail
	/// panels.
	///
	/// Every fold and unfold is pure MOVEMENT. An element that folds starts in its
	/// slot, travels down and leaves through the bottom edge of the window; an
	/// element that unfolds starts below that edge and travels up into its slot.
	/// Opacity is never animated here. A fold that only faded out read as "the
	/// toolbar vanished" instead of "the toolbar went down", which is the whole
	/// reason this class measures the travel distance it does (see
	/// <see cref="OffScreenDistanceOf"/>): once the element is outside the window it
	/// does not need to be transparent, it simply is not drawn.
	///
	/// EVERY animation in this class is LINEAR - no easing functions anywhere. That
	/// is the user's explicit ruling: constant-speed motion reads as calmer on a
	/// presentation overlay, and a linear clock is the cheapest there is to run.
	/// Where an eased curve used to shape a rise or a slide, the same duration now
	/// runs at a constant rate.
	///
	/// The rise takes <see cref="EntryDurationSeconds"/> = 0.5 seconds; the sink
	/// takes <see cref="ExitDurationSeconds"/> = 0.3 seconds, because pulling back
	/// in feels snappier than leaving. There is no overshoot and no bounce: an
	/// earlier version shot past its slot by 8px and settled back, which read as a
	/// bounce and was not wanted.
	///
	/// Opacity is set, but as a plain value rather than an animation: FloatUp writes
	/// the resting 1.0 before the element can be drawn, which is what undoes the zero
	/// the caller used to hide it and the 30% the idle-dim storyboards leave on the
	/// side toolbars. A running opacity clock is cancelled for the same reason - a
	/// base value cannot be read underneath one.
	///
	/// Both rise and sink are started with BeginAnimation rather than through a
	/// Storyboard, and that is not a style choice. A Storyboard whose target is a
	/// Transform silently does nothing: Storyboard.SetTarget stores the Freezable as
	/// a name reference inside the storyboard, the transform is not registered in the
	/// containing object's namescope, and the lookup fails - with no error. The
	/// opacity part of the same storyboard worked, which is exactly why the toolbars
	/// used to fade in but never move. BeginAnimation targets the object directly and
	/// cannot fail that way.
	///
	/// The thumbnail and tool panels are the exception to all of the above: they do
	/// not slide or travel at all. Opening one EXTENDS its host upward - the host's
	/// height grows from zero with the bottom edge pinned, so the panel reads as
	/// unfolding out of the toolbar it belongs to - and closing retracts the same
	/// way. See <see cref="ExtendUp"/> and <see cref="RetractDown"/>.
	/// </summary>
	internal static class ToolbarAnimation
	{
		/// <summary>Length of the rise, in seconds.</summary>
		internal const double EntryDurationSeconds = 0.5;

		/// <summary>Pulling back in is quicker than rising, which feels snappier.</summary>
		private const double ExitDurationSeconds = 0.3;

		/// <summary>Length of one panel extension or retraction, in seconds.</summary>
		internal const double ExtendDurationSeconds = 0.3;

		/// <summary>
		/// How far past the bottom edge the travel goes, so a pixel of the element
		/// cannot peek over the edge at the start of a rise or the end of a sink.
		/// </summary>
		private const double EdgePad = 2.0;

		/// <summary>Used when the element has no measurable height yet.</summary>
		private const double FallbackDistance = 48.0;

		private static readonly Duration EntryDuration = new Duration(TimeSpan.FromSeconds(EntryDurationSeconds));
		private static readonly Duration ExitDuration = new Duration(TimeSpan.FromSeconds(ExitDurationSeconds));
		private static readonly Duration ExtendDuration = new Duration(TimeSpan.FromSeconds(ExtendDurationSeconds));

		/// <summary>Returns (and installs if needed) the TranslateTransform that carries the animation.</summary>
		internal static TranslateTransform GetTransform(FrameworkElement element)
		{
			TranslateTransform transform = element.RenderTransform as TranslateTransform;
			if (transform == null)
			{
				transform = new TranslateTransform();
				element.RenderTransform = transform;
			}
			return transform;
		}

		/// <summary>
		/// Brings an element up from below the bottom edge of the window and lets it
		/// come to rest in the slot it already occupies.
		///
		/// It travels the whole of its own height (plus the gap under it), not a
		/// fraction of it, so the movement is the thing that is seen - there is no
		/// fade left to hide a rise that barely moves.
		/// </summary>
		internal static void FloatUp(FrameworkElement element)
		{
			if (element == null)
			{
				return;
			}
			element.Visibility = Visibility.Visible;
			element.IsHitTestVisible = true;

			// Opacity is settled HERE, before the first frame can draw the element.
			// There is no fade to cover for it any more, so the resting value has to be
			// the base value from the moment the element becomes visible - and it has
			// to cancel the clock first, because the idle-dim storyboards leave the
			// side toolbars holding 30% and a base value cannot be read underneath an
			// active animation.
			element.BeginAnimation(UIElement.OpacityProperty, null);
			element.Opacity = 1.0;

			TranslateTransform transform = GetTransform(element);
			Begin(element, transform, EntryDuration, true, null);
		}

		/// <summary>
		/// Extends a host upward: its height grows from zero to
		/// <paramref name="targetHeight"/> with the element's BOTTOM edge pinned,
		/// so whatever stands inside it unfolds upward out of the thing below.
		///
		/// This is how the thumbnail panels open (each one stands in a host that
		/// also holds its side toolbar) and how the eraser and colour panels open
		/// (each host stands directly above the centre toolbar). The element inside
		/// is bottom-aligned, so growing the host's height moves only its top edge.
		///
		/// A completed extension leaves the height AT the target as the base value:
		/// the caller re-derives the target when the layout under it changes
		/// (ApplyToolbarPlacements on a tier switch), so nothing here needs to hold
		/// a clock open.
		/// </summary>
		internal static void ExtendUp(FrameworkElement element, double targetHeight)
		{
			if (element == null)
			{
				return;
			}

			element.Visibility = Visibility.Visible;
			element.IsHitTestVisible = true;

			// Cancel whatever height clock is running before writing the base value,
			// exactly as Begin does for the transform: two animations on one property
			// would fight, and the from value below has to be the base value.
			element.BeginAnimation(FrameworkElement.HeightProperty, null);
			element.Height = 0.0;

			DoubleAnimation extend = new DoubleAnimation(0.0, targetHeight, ExtendDuration)
			{
				FillBehavior = FillBehavior.Stop
			};
			extend.Completed += delegate
			{
				// Fold the animated value into the base, so the height rests at the
				// target with no clock attached.
				element.BeginAnimation(FrameworkElement.HeightProperty, null);
				element.Height = targetHeight;
			};
			element.BeginAnimation(FrameworkElement.HeightProperty, extend);
		}

		/// <summary>
		/// Retracts a host that <see cref="ExtendUp"/> opened: the height runs back
		/// down to zero and the caller's <paramref name="completed"/> decides what
		/// the collapsed element becomes (usually Visibility=Collapsed and an auto
		/// height again).
		///
		/// The collapse is the caller's job on a timer as well as here, for the same
		/// reason FloatDown needs a caller-supplied collapse: WPF does not raise
		/// Completed when a later animation on the same property replaces this one.
		/// </summary>
		internal static void RetractDown(FrameworkElement element, Action completed)
		{
			if (element == null)
			{
				if (completed != null)
				{
					completed();
				}
				return;
			}

			if (element.Visibility == Visibility.Collapsed)
			{
				if (completed != null)
				{
					completed();
				}
				return;
			}

			element.IsHitTestVisible = false;

			// From wherever the extension left it, not from a stale zero: an open
			// caught mid-extend retracts from the height it really has.
			double from = element.Height;
			if (double.IsNaN(from) || from <= 0.0)
			{
				from = element.ActualHeight;
			}
			if (double.IsNaN(from) || from <= 0.0)
			{
				// Nothing to retract: collapse straight away.
				if (completed != null)
				{
					completed();
				}
				return;
			}

			DoubleAnimation retract = new DoubleAnimation(from, 0.0, ExtendDuration)
			{
				FillBehavior = FillBehavior.Stop
			};
			retract.Completed += delegate
			{
				element.BeginAnimation(FrameworkElement.HeightProperty, null);
				element.Height = 0.0;

				if (completed != null)
				{
					completed();
				}
			};
			element.BeginAnimation(FrameworkElement.HeightProperty, retract);
		}

		/// <summary>
		/// Sinks an element down through the bottom edge of the window, then hands
		/// back to <paramref name="completed"/>.
		///
		/// The sink does not touch Opacity, and that is the point: the element stays
		/// exactly as opaque as it was on the way down, so what is seen is the bar
		/// dropping out of sight rather than the bar dimming away. It is hidden by
		/// leaving the window, which does not depend on anything finishing in a
		/// particular order. (Leaving the opacity alone also stops a toolbar the idle
		/// dim had at 30% from flashing bright on its way out.)
		/// </summary>
		internal static void FloatDown(FrameworkElement element, Action completed)
		{
			if (element == null)
			{
				if (completed != null)
				{
					completed();
				}
				return;
			}
			if (element.Visibility == Visibility.Collapsed)
			{
				if (completed != null)
				{
					completed();
				}
				return;
			}

			element.IsHitTestVisible = false;
			TranslateTransform transform = GetTransform(element);
			Begin(element, transform, ExitDuration, false, completed);
		}

		/// <summary>
		/// How far down an element has to travel to be entirely outside the window:
		/// the gap between its bottom edge and the bottom edge of the window, its own
		/// height, whatever it hangs over the top of its own box, and
		/// <see cref="EdgePad"/>.
		///
		/// All of that is measured rather than assumed. The toolbars stand on the
		/// bottom edge, so for them the gap is nothing and the travel is one bar - but
		/// the colour and eraser panels stand ON TOP of the bar, so their gap is the
		/// bar's height and their travel has to include it or they would stop in view.
		/// And the centre toolbar is laid out in a fixed 56px slot while its strip is
		/// as tall as the resolution tier makes it (up to 90), so it hangs over the top
		/// of its host: travel measured to the top of the box would leave that overhang
		/// sitting at the edge for the whole of a rise. Over-travel only lengthens the
		/// move; under-travel leaves a strip of toolbar on screen.
		///
		/// Everything here is device-independent pixels of the same coordinate space
		/// (element measured against the window), so nothing needs converting.
		///
		/// The caller has cleared the element's transform first - Begin does - or this
		/// would be measured from wherever a previous sink left it.
		/// </summary>
		private static double OffScreenDistanceOf(FrameworkElement element)
		{
			double height = element.ActualHeight;
			if (double.IsNaN(height) || height <= 0.0)
			{
				return FallbackDistance;
			}

			double gap = 0.0;
			double overhang = 0.0;
			try
			{
				// How far the element's bottom edge is above the bottom edge of the
				// window it is drawn in.
				FrameworkElement boundary = GetClipBoundary(element);
				if (boundary != null && !double.IsNaN(boundary.ActualHeight) && boundary.ActualHeight > 0.0)
				{
					Point bottom = element.TransformToAncestor(boundary).Transform(new Point(0.0, height));
					gap = boundary.ActualHeight - bottom.Y;

					// Never negative. A boundary shorter than the element's own position
					// means the window has not been laid out at the size it is really
					// going to be yet, and a gap of zero still asks for the full height
					// of travel - which is exactly what an element standing on the edge
					// needs, so the worst case is travelling further, never less.
					if (double.IsNaN(gap) || gap < 0.0)
					{
						gap = 0.0;
					}
				}

				// What the element paints above its own top edge, in its own coordinates.
				Rect descendants = VisualTreeHelper.GetDescendantBounds(element);
				if (!descendants.IsEmpty && descendants.Top < 0.0)
				{
					overhang = -descendants.Top;
				}
			}
			catch (Exception ex)
			{
				// A measurement that throws must not take the fold down with it. Falling
				// back to "stands on the edge" keeps the element out of sight, which is
				// where everything animated here is meant to end up either way.
				gap = 0.0;
				overhang = 0.0;
				Log.WriteDebug("travel measure failed: " + ex.Message);
			}

			double distance = gap + height + overhang + EdgePad;
			if (double.IsNaN(distance) || distance <= 0.0)
			{
				// Already below the edge: a token travel is all that is left to do.
				return FallbackDistance;
			}

			return distance;
		}

		/// <summary>
		/// The element that says where drawing stops: the window itself. Its arranged
		/// box is the rectangle the overlay is clipped to, and measuring to it rather
		/// than to its content also picks up whatever margin the content stands in -
		/// the root grid is inset by a few pixels in one of the adaptive states, and
		/// that inset would otherwise come straight out of the travel and leave a strip
		/// of toolbar at the edge. Returns null when the element is in no window yet.
		/// </summary>
		private static FrameworkElement GetClipBoundary(FrameworkElement element)
		{
			return Window.GetWindow(element);
		}

		private static void Begin(FrameworkElement element, TranslateTransform transform, Duration duration, bool entering, Action completed)
		{
			// Cancel whatever was running and put the element back in its slot: two
			// interrupted animations would otherwise fight over the transform, and the
			// travel distance below has to be measured from the slot rather than from
			// wherever the last one stopped.
			transform.BeginAnimation(TranslateTransform.YProperty, null);
			transform.Y = 0.0;

			double distance = OffScreenDistanceOf(element);
			double from = entering ? distance : 0;
			double to = entering ? 0 : distance;

			// The BASE value, written before the clock starts.
			//
			// On the way in the base is the off-screen position, so a frame drawn
			// before the clock has been sampled puts the element out of sight instead
			// of standing in its slot at full opacity. That frame is not
			// hypothetical: the rise is armed from CompositionTarget.Rendering, and
			// whether the first drawn frame sees the base or the animation is the
			// difference between "comes up from the edge" and "flashes into place".
			//
			// On the way out the base is the resting position, and the sink holds
			// off-screen (HoldEnd, the default) until Completed copies that into the
			// base further down.
			transform.Y = from;

			// One line per travel, because this is the number the whole effect rests on
			// and nobody can see it. travel = box means the element stands on the edge;
			// travel well above it is the gap it has to cross (the panels sit above the
			// bar); travel at the 48px fallback means the measurement failed, which is
			// what "it stopped in view" looks like from the log.
			Log.WriteDebug(string.Format(
				"{0} {1}: travel {2:F1}px (box {3:F1}) over {4:F2}s",
				entering ? "rise" : "sink",
				string.IsNullOrEmpty(element.Name) ? element.GetType().Name : element.Name,
				distance, element.ActualHeight, duration.TimeSpan.TotalSeconds));

			// Linear keyframes only: the class doc carries the user's ruling, and
			// LinearDoubleKeyFrame is the constant-rate frame - no easing function
			// anywhere on the clock.
			DoubleAnimationUsingKeyFrames rise = new DoubleAnimationUsingKeyFrames();
			rise.Duration = duration;
			rise.KeyFrames.Add(new LinearDoubleKeyFrame(from, KeyTime.FromTimeSpan(TimeSpan.Zero)));
			rise.KeyFrames.Add(new LinearDoubleKeyFrame(to, KeyTime.FromTimeSpan(duration.TimeSpan)));

			// ALWAYS attached, not only when a completion callback was supplied, and
			// attached before the animation starts: WPF does not raise Completed when
			// a later animation replaces this one, so a callback that lives here is a
			// bonus rather than the thing that hides anything.
			//
			// What it does is fold the animated value into the base (a rise would
			// otherwise keep an off-screen base under a finished clock, and a sink a
			// slot) and then hand on to the caller's collapse - the half-bar swap and
			// the panel hide both still want to know when the travel is over.
			//
			// Started on the transform itself, not through a Storyboard: see the note
			// on the class. Opacity is not animated any more, so there is no second
			// clock to keep in step with this one.
			rise.Completed += delegate
			{
				transform.Y = to;

				if (completed != null)
				{
					completed();
				}
			};
			transform.BeginAnimation(TranslateTransform.YProperty, rise);
		}
	}
}
