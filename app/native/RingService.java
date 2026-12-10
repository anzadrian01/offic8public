package app.offic8.office;

import android.app.Notification;
import android.app.NotificationChannel;
import android.app.NotificationManager;
import android.app.PendingIntent;
import android.app.Service;
import android.content.Context;
import android.content.Intent;
import android.content.pm.ServiceInfo;
import android.content.res.AssetFileDescriptor;
import android.media.AudioAttributes;
import android.media.MediaPlayer;
import android.media.RingtoneManager;
import android.os.Build;
import android.os.Handler;
import android.os.IBinder;
import android.os.Looper;
import android.os.PowerManager;
import android.os.VibrationEffect;
import android.os.Vibrator;
import androidx.core.app.NotificationCompat;
import androidx.core.content.ContextCompat;
import org.json.JSONObject;

// Rings: loops the Secretary's voice clip (call: ring.m4a, alarm: wake.m4a), vibrates, and shows the ring screen
// (RingActivity) over the lock screen. A call rings for 60 seconds, then becomes a missed call; an alarm keeps
// looping until Stop (at most 15 minutes).
public class RingService extends Service {
  static final String START = "app.offic8.office.RING_START", STOP = "app.offic8.office.RING_STOP";
  static final String CH_RING = "offic8_ring", CH_MISSED = "offic8_missed";
  static final int NOTIF = 4201, MISSED = 4202;
  static final String THEME = "public/m/themes/secretary-cafe/";
  static JSONObject current;
  static boolean running;
  private MediaPlayer player;
  private Vibrator vibrator;
  private PowerManager.WakeLock wake;
  private final Handler handler = new Handler(Looper.getMainLooper());

  static void start(Context c, JSONObject alarm) {
    Intent s = new Intent(c, RingService.class).setAction(START).putExtra("alarm", alarm.toString());
    try { ContextCompat.startForegroundService(c, s); }
    catch (Exception e) {
      // Android would not start ringing from the background: show the ring screen; it starts the sound itself.
      current = alarm;
      notifyRing(c, alarm);
    }
  }

  static void stop(Context c, String reason) {
    c.startService(new Intent(c, RingService.class).setAction(STOP).putExtra("reason", reason));
  }

  @Override public IBinder onBind(Intent i) { return null; }

  @Override
  public int onStartCommand(Intent intent, int flags, int startId) {
    String action = intent == null ? STOP : String.valueOf(intent.getAction());
    if (START.equals(action)) {
      try { current = new JSONObject(intent.getStringExtra("alarm")); } catch (Exception e) { stopSelf(); return START_NOT_STICKY; }
      running = true;
      Notification n = buildRing(this, current);
      if (Build.VERSION.SDK_INT >= 29) startForeground(NOTIF, n, ServiceInfo.FOREGROUND_SERVICE_TYPE_MEDIA_PLAYBACK);
      else startForeground(NOTIF, n);
      ring();
      Intent screen = new Intent(this, RingActivity.class).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_NO_USER_ACTION);
      try { startActivity(screen); } catch (Exception ignored) { /* the full-screen notification opens it */ }
      boolean call = !"alarm".equals(current.optString("kind"));
      handler.removeCallbacksAndMessages(null);
      handler.postDelayed(() -> finish(call ? "timeout" : "stop"), call ? 60000 : 15 * 60000);
      return START_NOT_STICKY;
    }
    String reason = intent == null ? "stop" : String.valueOf(intent.getStringExtra("reason"));
    if ("snooze".equals(reason) && current != null) {
      try {
        JSONObject a = new JSONObject(current.toString());
        a.put("id", a.optString("id") + "-s" + System.currentTimeMillis());
        a.put("repeat", "");
        a.put("at_ms", System.currentTimeMillis() + 5 * 60000);
        AlarmStore.put(this, a);
        AlarmStore.schedule(this, a);
      } catch (Exception ignored) {}
    }
    finish(reason);
    return START_NOT_STICKY;
  }

  private void finish(String reason) {
    handler.removeCallbacksAndMessages(null);
    JSONObject was = current;
    silence();
    RingActivity.closeIfOpen();
    if ("timeout".equals(reason) && was != null && !"alarm".equals(was.optString("kind"))) missed(this, was);
    current = null;
    running = false;
    stopForeground(true);
    stopSelf();
  }

  void ring() {
    silence();
    boolean alarm = "alarm".equals(current.optString("kind"));
    try {
      player = new MediaPlayer();
      player.setAudioAttributes(new AudioAttributes.Builder()
          .setUsage(alarm ? AudioAttributes.USAGE_ALARM : AudioAttributes.USAGE_NOTIFICATION_RINGTONE)
          .setContentType(AudioAttributes.CONTENT_TYPE_SPEECH).build());
      try {
        AssetFileDescriptor fd = getAssets().openFd(THEME + "voice/" + (alarm ? "wake.m4a" : "ring.m4a"));
        player.setDataSource(fd.getFileDescriptor(), fd.getStartOffset(), fd.getLength());
        fd.close();
      } catch (Exception noClip) {
        player.setDataSource(this, RingtoneManager.getDefaultUri(alarm ? RingtoneManager.TYPE_ALARM : RingtoneManager.TYPE_RINGTONE));
      }
      player.setLooping(true);
      player.prepare();
      player.start();
    } catch (Exception ignored) {}
    try {
      vibrator = (Vibrator) getSystemService(VIBRATOR_SERVICE);
      if (vibrator != null) vibrator.vibrate(VibrationEffect.createWaveform(new long[] { 0, 700, 600, 700, 1600 }, 0));
    } catch (Exception ignored) {}
    try {
      PowerManager pm = (PowerManager) getSystemService(POWER_SERVICE);
      wake = pm.newWakeLock(PowerManager.PARTIAL_WAKE_LOCK, "offic8:ring");
      wake.acquire(16 * 60000L);
    } catch (Exception ignored) {}
  }

  private void silence() {
    try { if (player != null) { player.stop(); player.release(); } } catch (Exception ignored) {}
    player = null;
    try { if (vibrator != null) vibrator.cancel(); } catch (Exception ignored) {}
    try { if (wake != null && wake.isHeld()) wake.release(); } catch (Exception ignored) {}
  }

  @Override public void onDestroy() { silence(); super.onDestroy(); }

  static void channels(Context c) {
    NotificationManager nm = (NotificationManager) c.getSystemService(NOTIFICATION_SERVICE);
    NotificationChannel ring = new NotificationChannel(CH_RING, "Calls and alarms", NotificationManager.IMPORTANCE_HIGH);
    ring.setDescription("The Secretary's in-app calls and wake-up alarms");
    ring.setSound(null, null);
    ring.enableVibration(false);
    ring.setLockscreenVisibility(Notification.VISIBILITY_PUBLIC);
    nm.createNotificationChannel(ring);
    nm.createNotificationChannel(new NotificationChannel(CH_MISSED, "Missed calls", NotificationManager.IMPORTANCE_DEFAULT));
  }

  static String title(JSONObject a) {
    return "alarm".equals(a.optString("kind")) ? "⏰ " + (a.optString("label").isEmpty() ? "Wake-up alarm" : a.optString("label")) : "📞 Secretary is calling";
  }

  static Notification buildRing(Context c, JSONObject a) {
    channels(c);
    boolean alarm = "alarm".equals(a.optString("kind"));
    PendingIntent screen = PendingIntent.getActivity(c, 11, new Intent(c, RingActivity.class).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_NO_USER_ACTION), PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
    NotificationCompat.Builder b = new NotificationCompat.Builder(c, CH_RING)
        .setSmallIcon(android.R.drawable.ic_lock_idle_alarm)
        .setContentTitle(title(a))
        .setContentText(alarm ? "Tap to open · Stop to silence" : (a.optString("label").isEmpty() ? "Swipe to answer" : a.optString("label")))
        .setPriority(NotificationCompat.PRIORITY_MAX)
        .setCategory(alarm ? NotificationCompat.CATEGORY_ALARM : NotificationCompat.CATEGORY_CALL)
        .setVisibility(NotificationCompat.VISIBILITY_PUBLIC)
        .setOngoing(true)
        .setFullScreenIntent(screen, true)
        .setContentIntent(screen);
    if (alarm) {
      b.addAction(0, "Stop", service(c, "stop", 21));
      b.addAction(0, "Snooze 5 min", service(c, "snooze", 22));
    } else {
      PendingIntent answer = PendingIntent.getActivity(c, 23, new Intent(c, RingActivity.class).setAction("answer").addFlags(Intent.FLAG_ACTIVITY_NEW_TASK), PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
      b.addAction(0, "Answer", answer);
      b.addAction(0, "Decline", service(c, "decline", 24));
    }
    return b.build();
  }

  static void notifyRing(Context c, JSONObject a) {
    try { ((NotificationManager) c.getSystemService(NOTIFICATION_SERVICE)).notify(NOTIF, buildRing(c, a)); } catch (Exception ignored) {}
  }

  static PendingIntent service(Context c, String reason, int code) {
    Intent i = new Intent(c, RingService.class).setAction(STOP).putExtra("reason", reason);
    return PendingIntent.getService(c, code, i, PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
  }

  static void missed(Context c, JSONObject a) {
    channels(c);
    Intent open = new Intent(c, MainActivity.class).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_CLEAR_TOP).putExtra("offic8_call", a.toString());
    PendingIntent pi = PendingIntent.getActivity(c, 31, open, PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
    Notification n = new NotificationCompat.Builder(c, CH_MISSED)
        .setSmallIcon(android.R.drawable.sym_call_missed)
        .setContentTitle("Missed call from Secretary")
        .setContentText(a.optString("label").isEmpty() ? "Tap to call her back" : a.optString("label"))
        .setAutoCancel(true).setContentIntent(pi).build();
    try { ((NotificationManager) c.getSystemService(NOTIFICATION_SERVICE)).notify(MISSED, n); } catch (Exception ignored) {}
  }
}
