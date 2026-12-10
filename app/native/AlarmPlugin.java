package app.offic8.office;

import android.Manifest;
import android.app.NotificationManager;
import android.content.Context;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.net.Uri;
import android.os.Build;
import android.os.PowerManager;
import android.provider.Settings;
import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import org.json.JSONArray;
import org.json.JSONObject;

// Used by the web app (/m) through Capacitor: OfficeAlarm.sync / status / setup / test / getLaunch.
@CapacitorPlugin(name = "OfficeAlarm")
public class AlarmPlugin extends Plugin {
  private static String pendingCall;

  @Override
  public void load() {
    take(getActivity().getIntent());
  }

  @Override
  protected void handleOnNewIntent(Intent intent) {
    super.handleOnNewIntent(intent);
    if (take(intent)) {
      JSObject d = new JSObject();
      d.put("call", pendingCall);
      notifyListeners("callAnswered", d, true);
    }
  }

  private boolean take(Intent intent) {
    if (intent == null || !intent.hasExtra("offic8_call")) return false;
    pendingCall = intent.getStringExtra("offic8_call");
    intent.removeExtra("offic8_call");
    return true;
  }

  // The call or alarm the owner just answered (once), or nothing.
  @PluginMethod
  public void getLaunch(PluginCall call) {
    JSObject r = new JSObject();
    if (pendingCall != null) { r.put("call", pendingCall); pendingCall = null; }
    call.resolve(r);
  }

  @PluginMethod
  public void sync(PluginCall call) {
    Context c = getContext();
    String thread = call.getString("thread", "");
    if (!thread.isEmpty()) AlarmStore.prefs(c).edit().putString("thread", thread).apply();
    JSArray alarms = call.getArray("alarms", new JSArray());
    int n;
    try { n = AlarmStore.replace(c, new JSONArray(alarms.toString())); }
    catch (Exception e) { call.reject("Bad alarm list: " + e.getMessage()); return; }
    AlarmReceiver.startPeriodicSync(c);
    JSObject r = status(c);
    r.put("scheduled", n);
    call.resolve(r);
  }

  @PluginMethod
  public void status(PluginCall call) { call.resolve(status(getContext())); }

  static JSObject status(Context c) {
    JSObject r = new JSObject();
    NotificationManager nm = (NotificationManager) c.getSystemService(Context.NOTIFICATION_SERVICE);
    PowerManager pm = (PowerManager) c.getSystemService(Context.POWER_SERVICE);
    r.put("notifications", nm.areNotificationsEnabled());
    r.put("exact", AlarmStore.canExact(c));
    r.put("fullScreen", Build.VERSION.SDK_INT < 34 || nm.canUseFullScreenIntent());
    r.put("battery", pm.isIgnoringBatteryOptimizations(c.getPackageName()));
    r.put("mic", c.checkSelfPermission(Manifest.permission.RECORD_AUDIO) == PackageManager.PERMISSION_GRANTED);
    // "Display over other apps": lets the ring screen open even while the phone is in use (otherwise Android shows a small banner).
    r.put("overlay", Settings.canDrawOverlays(c));
    return r;
  }

  // One permission step per tap: notifications → exact alarms → full-screen ring screen → run in background.
  @PluginMethod
  public void setup(PluginCall call) {
    Context c = getContext();
    JSObject s = status(c);
    Uri pkg = Uri.parse("package:" + c.getPackageName());
    try {
      if (!s.getBool("notifications")) {
        if (Build.VERSION.SDK_INT >= 33 && getActivity().checkSelfPermission(Manifest.permission.POST_NOTIFICATIONS) != PackageManager.PERMISSION_GRANTED)
          getActivity().requestPermissions(new String[] { Manifest.permission.POST_NOTIFICATIONS, Manifest.permission.RECORD_AUDIO }, 41);
        else getActivity().startActivity(new Intent(Settings.ACTION_APP_NOTIFICATION_SETTINGS).putExtra(Settings.EXTRA_APP_PACKAGE, c.getPackageName()));
        s.put("step", "notifications");
      } else if (!s.getBool("exact")) {
        getActivity().startActivity(new Intent(Settings.ACTION_REQUEST_SCHEDULE_EXACT_ALARM, pkg));
        s.put("step", "exact");
      } else if (!s.getBool("fullScreen")) {
        getActivity().startActivity(new Intent(Settings.ACTION_MANAGE_APP_USE_FULL_SCREEN_INTENT, pkg));
        s.put("step", "fullScreen");
      } else if (!s.getBool("overlay")) {
        getActivity().startActivity(new Intent(Settings.ACTION_MANAGE_OVERLAY_PERMISSION, pkg));
        s.put("step", "overlay");
      } else if (!s.getBool("battery")) {
        getActivity().startActivity(new Intent(Settings.ACTION_REQUEST_IGNORE_BATTERY_OPTIMIZATIONS, pkg));
        s.put("step", "battery");
      } else if (!s.getBool("mic")) {
        getActivity().requestPermissions(new String[] { Manifest.permission.RECORD_AUDIO }, 42);
        s.put("step", "mic");
      } else s.put("step", "done");
    } catch (Exception e) {
      s.put("step", "error");
      s.put("error", String.valueOf(e.getMessage()));
    }
    call.resolve(s);
  }

  // Ring in a few seconds, to try the ring screen.
  @PluginMethod
  public void test(PluginCall call) {
    try {
      JSONObject a = new JSONObject();
      a.put("id", "test-" + System.currentTimeMillis());
      a.put("kind", call.getString("kind", "call"));
      a.put("label", call.getString("label", "Test call"));
      a.put("agenda", call.getBoolean("agenda", false));
      a.put("repeat", "");
      a.put("at_ms", System.currentTimeMillis() + 1000L * call.getInt("seconds", 5));
      AlarmStore.put(getContext(), a);
      AlarmStore.schedule(getContext(), a);
      call.resolve(status(getContext()));
    } catch (Exception e) { call.reject(String.valueOf(e.getMessage())); }
  }
}
