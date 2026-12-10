package app.offic8.office;

import android.app.Activity;
import android.app.KeyguardManager;
import android.content.Intent;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Color;
import android.graphics.Typeface;
import android.graphics.drawable.GradientDrawable;
import android.os.Build;
import android.os.Bundle;
import android.view.Gravity;
import android.view.View;
import android.view.WindowManager;
import android.widget.Button;
import android.widget.FrameLayout;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.TextView;
import java.io.InputStream;
import java.lang.ref.WeakReference;
import java.text.SimpleDateFormat;
import java.util.Date;
import java.util.Locale;
import org.json.JSONObject;

// The ring screen, shown over the lock screen. Call: swipe LEFT to answer, RIGHT to decline.
// Alarm: the voice loop plays until Stop (or Snooze 5 min).
public class RingActivity extends Activity {
  static WeakReference<RingActivity> open = new WeakReference<>(null);

  static void closeIfOpen() {
    RingActivity a = open.get();
    if (a != null) a.runOnUiThread(a::finish);
  }

  @Override
  protected void onCreate(Bundle saved) {
    super.onCreate(saved);
    open = new WeakReference<>(this);
    if (Build.VERSION.SDK_INT >= 27) { setShowWhenLocked(true); setTurnScreenOn(true); }
    else getWindow().addFlags(WindowManager.LayoutParams.FLAG_SHOW_WHEN_LOCKED | WindowManager.LayoutParams.FLAG_TURN_SCREEN_ON);
    getWindow().addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
    JSONObject a = RingService.current;
    if (a == null) { finish(); return; }
    if ("answer".equals(getIntent().getAction())) { answer(a); return; }
    if (!RingService.running) RingService.start(this, a);
    build(a);
  }

  @Override
  protected void onNewIntent(Intent intent) {
    super.onNewIntent(intent);
    if ("answer".equals(intent.getAction()) && RingService.current != null) answer(RingService.current);
  }

  @Override
  protected void onDestroy() {
    if (open.get() == this) open = new WeakReference<>(null);
    super.onDestroy();
  }

  @Override
  public void onBackPressed() { /* answer, decline or stop */ }

  private int dp(float v) { return Math.round(v * getResources().getDisplayMetrics().density); }

  private TextView text(String s, float sp, int color, boolean bold) {
    TextView t = new TextView(this);
    t.setText(s);
    t.setTextSize(sp);
    t.setTextColor(color);
    t.setGravity(Gravity.CENTER);
    if (bold) t.setTypeface(Typeface.DEFAULT_BOLD);
    t.setShadowLayer(dp(6), 0, dp(1), 0xAA000000);
    return t;
  }

  private void build(JSONObject a) {
    boolean alarm = "alarm".equals(a.optString("kind"));
    FrameLayout root = new FrameLayout(this);
    root.setBackgroundColor(0xFF18110D);
    ImageView bg = new ImageView(this);
    bg.setScaleType(ImageView.ScaleType.CENTER_CROP);
    try (InputStream in = getAssets().open(RingService.THEME + "v/poster.jpg")) { Bitmap b = BitmapFactory.decodeStream(in); bg.setImageBitmap(b); } catch (Exception ignored) {}
    root.addView(bg, new FrameLayout.LayoutParams(-1, -1));
    View shade = new View(this);
    GradientDrawable g = new GradientDrawable(GradientDrawable.Orientation.TOP_BOTTOM, new int[] { 0xCC000000, 0x22000000, 0x33000000, 0xEE000000 });
    shade.setBackground(g);
    root.addView(shade, new FrameLayout.LayoutParams(-1, -1));

    LinearLayout top = new LinearLayout(this);
    top.setOrientation(LinearLayout.VERTICAL);
    top.setGravity(Gravity.CENTER_HORIZONTAL);
    top.setPadding(dp(24), dp(56), dp(24), 0);
    if (alarm) {
      top.addView(text(new SimpleDateFormat("h:mm", Locale.US).format(new Date()), 72, Color.WHITE, true));
      top.addView(text("⏰ " + (a.optString("label").isEmpty() ? "Time to wake up" : a.optString("label")), 22, 0xFFF6EEE6, true));
      top.addView(text("Secretary", 16, 0xFFD9A35B, false));
    } else {
      top.addView(text("OFFIC8 · incoming call", 14, 0xFFD9A35B, false));
      top.addView(text("Secretary", 40, Color.WHITE, true));
      if (!a.optString("label").isEmpty()) top.addView(text(a.optString("label"), 18, 0xFFF6EEE6, false));
    }
    FrameLayout.LayoutParams tl = new FrameLayout.LayoutParams(-1, -2, Gravity.TOP);
    root.addView(top, tl);

    LinearLayout bottom = new LinearLayout(this);
    bottom.setOrientation(LinearLayout.VERTICAL);
    bottom.setGravity(Gravity.CENTER_HORIZONTAL);
    bottom.setPadding(dp(20), 0, dp(20), dp(48));
    if (alarm) {
      Button stop = new Button(this);
      stop.setText("Stop");
      stop.setTextSize(26);
      stop.setTextColor(0xFF2A1D14);
      stop.setAllCaps(false);
      GradientDrawable sb = new GradientDrawable();
      sb.setShape(GradientDrawable.OVAL);
      sb.setColor(0xFFD9A35B);
      stop.setBackground(sb);
      stop.setOnClickListener(v -> stopAlarm(a));
      bottom.addView(stop, new LinearLayout.LayoutParams(dp(150), dp(150)));
      TextView snooze = text("Snooze 5 min", 18, Color.WHITE, false);
      snooze.setPadding(dp(16), dp(22), dp(16), dp(8));
      snooze.setOnClickListener(v -> { RingService.stop(this, "snooze"); finish(); });
      bottom.addView(snooze);
    } else {
      bottom.addView(text("‹  swipe left to answer      swipe right to decline  ›", 14, 0xFFF6EEE6, false));
      SwipeCallView swipe = new SwipeCallView(this);
      swipe.listener = new SwipeCallView.Listener() {
        public void onAnswer() { answer(a); }
        public void onDecline() { RingService.stop(RingActivity.this, "decline"); finish(); }
      };
      LinearLayout.LayoutParams sl = new LinearLayout.LayoutParams(-1, dp(92));
      sl.topMargin = dp(14);
      bottom.addView(swipe, sl);
    }
    root.addView(bottom, new FrameLayout.LayoutParams(-1, -2, Gravity.BOTTOM));
    setContentView(root);
  }

  // Stop: silence it. If the alarm asked for the agenda, open the app and the Secretary tells it.
  private void stopAlarm(JSONObject a) {
    RingService.stop(this, "stop");
    if (a.optBoolean("agenda")) openApp(a);
    finish();
  }

  private void answer(JSONObject a) {
    RingService.stop(this, "answer");
    openApp(a);
    finish();
  }

  private void openApp(JSONObject a) {
    Intent i = new Intent(this, MainActivity.class).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_CLEAR_TOP | Intent.FLAG_ACTIVITY_SINGLE_TOP).putExtra("offic8_call", a.toString());
    KeyguardManager km = (KeyguardManager) getSystemService(KEYGUARD_SERVICE);
    if (km != null && km.isKeyguardLocked()) km.requestDismissKeyguard(this, null);
    startActivity(i);
  }
}
