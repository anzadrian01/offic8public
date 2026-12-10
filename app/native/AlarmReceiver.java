package app.offic8.office;

import android.app.AlarmManager;
import android.app.PendingIntent;
import android.content.BroadcastReceiver;
import android.content.Context;
import android.content.Intent;
import android.os.SystemClock;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.net.URLEncoder;
import org.json.JSONArray;
import org.json.JSONObject;

// RING: an alarm came due → start the ringing (RingService). SYNC: every ~15 minutes, fetch the alarm list
// from OFFIC8 so calls and alarms set from Telegram or the office reach this phone while the app is closed.
// BOOT_COMPLETED / MY_PACKAGE_REPLACED: schedule everything again.
public class AlarmReceiver extends BroadcastReceiver {
  static final String BASE = "https://offic8.anzadrian01.workers.dev";

  @Override
  public void onReceive(Context c, Intent intent) {
    String action = intent.getAction() == null ? "" : intent.getAction();
    if (action.equals(Intent.ACTION_BOOT_COMPLETED) || action.equals(Intent.ACTION_MY_PACKAGE_REPLACED) || action.equals("android.intent.action.LOCKED_BOOT_COMPLETED")) {
      AlarmStore.rescheduleAll(c);
      startPeriodicSync(c);
      return;
    }
    if (action.equals("app.offic8.office.SYNC")) {
      final PendingResult done = goAsync();
      new Thread(() -> { try { syncNow(c); } catch (Exception ignored) {} finally { done.finish(); } }).start();
      return;
    }
    String id = intent.getStringExtra("id");
    if (id == null) return;
    JSONObject a = AlarmStore.find(c, id);
    if (a == null) return;
    if (AlarmStore.rang(c, a)) return;
    try {
      JSONObject ring = new JSONObject(a.toString());
      AlarmStore.markRang(c, a);
      if (a.optString("repeat").isEmpty()) AlarmStore.remove(c, id);
      else { AlarmStore.rollForward(a, System.currentTimeMillis() + 1000); AlarmStore.put(c, a); AlarmStore.schedule(c, a); }
      RingService.start(c, ring);
    } catch (Exception ignored) {}
  }

  static void startPeriodicSync(Context c) {
    if (AlarmStore.prefs(c).getString("thread", "").isEmpty()) return;
    AlarmManager am = (AlarmManager) c.getSystemService(Context.ALARM_SERVICE);
    Intent i = new Intent(c, AlarmReceiver.class).setAction("app.offic8.office.SYNC");
    PendingIntent pi = PendingIntent.getBroadcast(c, 99, i, PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
    am.setInexactRepeating(AlarmManager.ELAPSED_REALTIME_WAKEUP, SystemClock.elapsedRealtime() + AlarmManager.INTERVAL_FIFTEEN_MINUTES, AlarmManager.INTERVAL_FIFTEEN_MINUTES, pi);
  }

  static void syncNow(Context c) throws Exception {
    String thread = AlarmStore.prefs(c).getString("thread", "");
    if (thread.isEmpty()) return;
    HttpURLConnection h = (HttpURLConnection) new URL(BASE + "/api/m/alarms?device=app&thread=" + URLEncoder.encode(thread, "UTF-8")).openConnection();
    h.setConnectTimeout(15000);
    h.setReadTimeout(20000);
    if (h.getResponseCode() != 200) return;
    InputStream in = h.getInputStream();
    ByteArrayOutputStream out = new ByteArrayOutputStream();
    byte[] buf = new byte[8192];
    for (int n; (n = in.read(buf)) > 0; ) out.write(buf, 0, n);
    in.close();
    AlarmStore.replace(c, new JSONArray(out.toString("UTF-8")));
  }
}
