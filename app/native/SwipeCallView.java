package app.offic8.office;

import android.animation.ValueAnimator;
import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Paint;
import android.graphics.RectF;
import android.view.MotionEvent;
import android.view.View;

// Incoming-call slider: drag the round button LEFT (green, answer) or RIGHT (red, decline).
public class SwipeCallView extends View {
  interface Listener { void onAnswer(); void onDecline(); }
  Listener listener;
  private final Paint track = new Paint(Paint.ANTI_ALIAS_FLAG), knob = new Paint(Paint.ANTI_ALIAS_FLAG), green = new Paint(Paint.ANTI_ALIAS_FLAG), red = new Paint(Paint.ANTI_ALIAS_FLAG), label = new Paint(Paint.ANTI_ALIAS_FLAG), icon = new Paint(Paint.ANTI_ALIAS_FLAG);
  private float offset = 0, downX = 0;
  private boolean dragging = false, done = false;
  private float pulse = 0;
  private final ValueAnimator pulser = ValueAnimator.ofFloat(0, 1);

  public SwipeCallView(Context c) {
    super(c);
    track.setColor(0x55FFFFFF);
    knob.setColor(0xFFFFF8EE);
    green.setColor(0xFF22A45D);
    red.setColor(0xFFD93B3B);
    label.setColor(0xFFFFFFFF);
    label.setTextAlign(Paint.Align.CENTER);
    icon.setTextAlign(Paint.Align.CENTER);
    pulser.setDuration(1400);
    pulser.setRepeatCount(ValueAnimator.INFINITE);
    pulser.addUpdateListener(a -> { pulse = (float) a.getAnimatedValue(); if (!dragging) invalidate(); });
    pulser.start();
  }

  @Override
  protected void onDetachedFromWindow() { pulser.cancel(); super.onDetachedFromWindow(); }

  private float r() { return getHeight() / 2f; }
  private float maxOffset() { return getWidth() / 2f - r(); }

  @Override
  protected void onDraw(Canvas c) {
    float w = getWidth(), h = getHeight(), r = r(), cx = w / 2f + offset;
    c.drawRoundRect(new RectF(0, 0, w, h), r, r, track);
    float d = getResources().getDisplayMetrics().density;
    // Answer (left) and decline (right) targets.
    float glow = 1 + 0.06f * (float) Math.sin(pulse * Math.PI * 2);
    c.drawCircle(r, h / 2, (r - 6 * d) * (offset < 0 ? 1.1f : glow), green);
    c.drawCircle(w - r, h / 2, (r - 6 * d) * (offset > 0 ? 1.1f : 1f), red);
    icon.setTextSize(r * 0.8f);
    c.drawText("📞", r, h / 2 + r * 0.28f, icon);
    c.drawText("✖", w - r, h / 2 + r * 0.28f, icon);
    label.setTextSize(13 * d);
    label.setAlpha(offset == 0 ? 200 : 90);
    c.drawText("Answer", r + r * 1.6f, h / 2 + 5 * d, label);
    c.drawText("Decline", w - r - r * 1.6f, h / 2 + 5 * d, label);
    // The knob in the middle, following the finger.
    float nudge = dragging ? 0 : (float) Math.sin(pulse * Math.PI * 2) * -6 * d;
    c.drawCircle(cx + nudge, h / 2, r - 4 * d, knob);
    icon.setTextSize(r * 0.75f);
    c.drawText("☎", cx + nudge, h / 2 + r * 0.26f, icon);
  }

  @Override
  public boolean onTouchEvent(MotionEvent e) {
    if (done) return true;
    switch (e.getActionMasked()) {
      case MotionEvent.ACTION_DOWN:
        dragging = true; downX = e.getX() - offset; getParent().requestDisallowInterceptTouchEvent(true); return true;
      case MotionEvent.ACTION_MOVE:
        offset = Math.max(-maxOffset(), Math.min(maxOffset(), e.getX() - downX)); invalidate(); return true;
      case MotionEvent.ACTION_UP:
      case MotionEvent.ACTION_CANCEL:
        dragging = false;
        float m = maxOffset();
        if (offset <= -m * 0.7f) { done = true; offset = -m; invalidate(); if (listener != null) listener.onAnswer(); }
        else if (offset >= m * 0.7f) { done = true; offset = m; invalidate(); if (listener != null) listener.onDecline(); }
        else {
          ValueAnimator back = ValueAnimator.ofFloat(offset, 0);
          back.setDuration(220);
          back.addUpdateListener(a -> { offset = (float) a.getAnimatedValue(); invalidate(); });
          back.start();
        }
        performClick();
        return true;
    }
    return super.onTouchEvent(e);
  }

  @Override
  public boolean performClick() { return super.performClick(); }
}
