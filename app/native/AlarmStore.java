package app.offic8.office;

import android.app.AlarmManager;
import android.app.PendingIntent;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.os.Build;
import org.json.JSONArray;
import org.json.JSONObject;

// The phone's copy of the alarm list (from the OFFIC8 server), scheduled with Android's AlarmManager
// so the phone rings even when the app is closed. Survives reboots (BootReceiver schedules them again).
public class AlarmStore {
  static final String PREFS = "offic8_alarms";
  static final long DAY = 24L * 60 * 60 * 1000;

  static SharedPreferences prefs(Context c) { return c.getSharedPreferences(PREFS, Context.MODE_PRIVATE); }

  // Rings that already happened ("id@time"), so a sync right after a ring cannot schedule the same call again.
  static String ringKey(JSONObject a) { return a.optString("id") + "@" + a.optLong("at_ms"); }
  static boolean rang(Context c, JSONObject a) {
    try { return new JSONObject(prefs(c).getString("rang", "{}")).has(ringKey(a)); } catch (Exception e) { return false; }
  }
  static void markRang(Context c, JSONObject a) {
    try {
      JSONObject r = new JSONObject(prefs(c).getString("rang", "{}")), keep = new JSONObject();
      long now = System.currentTimeMillis();
      java.util.Iterator<String> it = r.keys();
      while (it.hasNext()) { String k = it.next(); if (now - r.optLong(k) < 3 * DAY) keep.put(k, r.optLong(k)); }
      keep.put(ringKey(a), now);
      prefs(c).edit().putString("rang", keep.toString()).apply();
    } catch (Exception ignored) {}
  }

  static JSONArray all(Context c) {
    try { return new JSONArray(prefs(c).getString("list", "[]")); } catch (Exception e) { return new JSONArray(); }
  }

  static void save(Context c, JSONArray list) { prefs(c).edit().putString("list", list.toString()).apply(); }

  static JSONObject find(Context c, String id) {
    JSONArray list = all(c);
    for (int i = 0; i < list.length(); i++) { JSONObject a = list.optJSONObject(i); if (a != null && id.equals(a.optString("id"))) return a; }
    return null;
  }

  static void put(Context c, JSONObject alarm) {
    JSONArray list = all(c), out = new JSONArray();
    for (int i = 0; i < list.length(); i++) { JSONObject a = list.optJSONObject(i); if (a != null && !alarm.optString("id").equals(a.optString("id"))) out.put(a); }
    out.put(alarm);
    save(c, out);
  }

  static void remove(Context c, String id) {
    JSONArray list = all(c), out = new JSONArray();
    for (int i = 0; i < list.length(); i++) { JSONObject a = list.optJSONObject(i); if (a != null && !id.equals(a.optString("id"))) out.put(a); }
    save(c, out);
  }

  static PendingIntent pending(Context c, String id) {
    Intent i = new Intent(c, AlarmReceiver.class).setAction("app.offic8.office.RING").putExtra("id", id);
    return PendingIntent.getBroadcast(c, id.hashCode(), i, PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
  }

  static boolean canExact(Context c) {
    AlarmManager am = (AlarmManager) c.getSystemService(Context.ALARM_SERVICE);
    return Build.VERSION.SDK_INT < 31 || am.canScheduleExactAlarms();
  }

  static void schedule(Context c, JSONObject a) {
    AlarmManager am = (AlarmManager) c.getSystemService(Context.ALARM_SERVICE);
    long at = a.optLong("at_ms");
    if (at < System.currentTimeMillis() - 60000) return;
    PendingIntent pi = pending(c, a.optString("id"));
    if (canExact(c)) {
      Intent open = new Intent(c, MainActivity.class).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
      PendingIntent show = PendingIntent.getActivity(c, 7, open, PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
      am.setAlarmClock(new AlarmManager.AlarmClockInfo(at, show), pi);
    } else {
      am.setAndAllowWhileIdle(AlarmManager.RTC_WAKEUP, at, pi);
    }
  }

  static void cancel(Context c, String id) {
    AlarmManager am = (AlarmManager) c.getSystemService(Context.ALARM_SERVICE);
    am.cancel(pending(c, id));
  }

  // Replace the whole list with the server's; returns how many are scheduled.
  static int replace(Context c, JSONArray fresh) {
    JSONArray old = all(c);
    for (int i = 0; i < old.length(); i++) { JSONObject a = old.optJSONObject(i); if (a != null) cancel(c, a.optString("id")); }
    JSONArray keep = new JSONArray();
    long now = System.currentTimeMillis();
    for (int i = 0; i < fresh.length(); i++) {
      JSONObject a = fresh.optJSONObject(i);
      if (a == null || a.optString("id").isEmpty()) continue;
      if (a.optLong("at_ms") < now - 60000 && a.optString("repeat").isEmpty()) continue;
      rollForward(a, now);
      if (rang(c, a)) continue;
      keep.put(a);
      schedule(c, a);
    }
    save(c, keep);
    return keep.length();
  }

  static void rescheduleAll(Context c) {
    JSONArray list = all(c), keep = new JSONArray();
    long now = System.currentTimeMillis();
    for (int i = 0; i < list.length(); i++) {
      JSONObject a = list.optJSONObject(i);
      if (a == null) continue;
      if (a.optLong("at_ms") < now - 60000 && a.optString("repeat").isEmpty()) continue;
      rollForward(a, now);
      keep.put(a);
      schedule(c, a);
    }
    save(c, keep);
  }

  // Repeating alarms: the next time after now (weekdays = Monday to Friday, Philippine time).
  static void rollForward(JSONObject a, long now) {
    String repeat = a.optString("repeat");
    if (repeat.isEmpty()) return;
    long t = a.optLong("at_ms");
    for (int i = 0; i < 400 && (t <= now || ("weekdays".equals(repeat) && isWeekend(t))); i++) t += DAY;
    try { a.put("at_ms", t); } catch (Exception ignored) {}
  }

  static boolean isWeekend(long t) {
    java.util.Calendar cal = java.util.Calendar.getInstance(java.util.TimeZone.getTimeZone("Asia/Manila"));
    cal.setTimeInMillis(t);
    int d = cal.get(java.util.Calendar.DAY_OF_WEEK);
    return d == java.util.Calendar.SATURDAY || d == java.util.Calendar.SUNDAY;
  }
}
