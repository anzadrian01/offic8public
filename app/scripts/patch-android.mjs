// Adds what the OFFIC8 web app needs on Android after `cap add android`:
// microphone (voice messages and call mode) and a portrait-friendly, resizable activity.
import { readFileSync, writeFileSync, existsSync, readdirSync, copyFileSync, rmSync } from "node:fs";
// Two apps from one project: the Secretary phone app (default) and the office app (OFFIC8_APP=office,
// built with app/office/capacitor.config.json): the full office, no ring screen or alarms.
const OFFICE = process.env.OFFIC8_APP === "office";
const appId = JSON.parse(readFileSync("capacitor.config.json", "utf8")).appId;
const path = "android/app/src/main/AndroidManifest.xml";
let xml = readFileSync(path, "utf8");
const perms = OFFICE ? ["android.permission.INTERNET", "android.permission.RECORD_AUDIO", "android.permission.MODIFY_AUDIO_SETTINGS"] : ["android.permission.INTERNET", "android.permission.RECORD_AUDIO", "android.permission.MODIFY_AUDIO_SETTINGS",
  // In-app calls and alarms: ring at the time (exact alarms), over the lock screen, with sound, after reboots, in the background.
  "android.permission.POST_NOTIFICATIONS", "android.permission.SCHEDULE_EXACT_ALARM", "android.permission.USE_EXACT_ALARM",
  "android.permission.USE_FULL_SCREEN_INTENT", "android.permission.FOREGROUND_SERVICE", "android.permission.FOREGROUND_SERVICE_MEDIA_PLAYBACK",
  "android.permission.VIBRATE", "android.permission.WAKE_LOCK", "android.permission.RECEIVE_BOOT_COMPLETED",
  "android.permission.REQUEST_IGNORE_BATTERY_OPTIMIZATIONS", "android.permission.DISABLE_KEYGUARD", "android.permission.SYSTEM_ALERT_WINDOW"];
for (const p of perms) {
  if (!xml.includes(`android:name="${p}"`)) xml = xml.replace("</manifest>", `    <uses-permission android:name="${p}" />\n</manifest>`);
}
if (!xml.includes("android.hardware.microphone")) xml = xml.replace("</manifest>", `    <uses-feature android:name="android.hardware.microphone" android:required="false" />\n</manifest>`);
if (!xml.includes("android:windowSoftInputMode")) xml = xml.replace(/<activity\b/, `<activity android:windowSoftInputMode="adjustResize"`);
// The ring screen, the ringing service and the alarm/boot receiver.
if (!OFFICE && !xml.includes(".RingActivity")) xml = xml.replace("</application>", `        <activity android:name=".RingActivity" android:exported="false" android:showWhenLocked="true" android:turnScreenOn="true"
            android:launchMode="singleInstance" android:excludeFromRecents="true" android:taskAffinity="app.offic8.office.ring"
            android:screenOrientation="portrait" android:theme="@android:style/Theme.DeviceDefault.NoActionBar.Fullscreen" />
        <service android:name=".RingService" android:exported="false" android:foregroundServiceType="mediaPlayback" />
        <receiver android:name=".AlarmReceiver" android:exported="false">
            <intent-filter>
                <action android:name="android.intent.action.BOOT_COMPLETED" />
                <action android:name="android.intent.action.MY_PACKAGE_REPLACED" />
            </intent-filter>
        </receiver>
    </application>`);
writeFileSync(path, xml);
console.log("AndroidManifest.xml patched:", perms.join(", "));

// App icon: the Secretary (PNG launcher icons for every density; the default adaptive icon is removed).
const res = "android/app/src/main/res";
const icons = OFFICE ? "icons-office" : "icons";
for (const dir of readdirSync(icons)) {
  for (const f of readdirSync(icons + "/" + dir)) if (existsSync(res + "/" + dir)) copyFileSync(icons + "/" + dir + "/" + f, res + "/" + dir + "/" + f);
}
if (existsSync(res + "/mipmap-anydpi-v26")) rmSync(res + "/mipmap-anydpi-v26", { recursive: true, force: true });
console.log("Launcher icons replaced:", icons);

// The default theme ships inside the APK: the app answers /m/themes/<id>/ media (videos, voice clips, images) from its own files
// (copied to www/m by the build), so they never need downloading. Anything not bundled loads from the web.
const pkgDir = "android/app/src/main/java/" + appId.replace(/\./g, "/");
// In-app calls and alarms (Java sources in app/native): Secretary app only.
if (!OFFICE) {
  for (const f of readdirSync("native")) if (f.endsWith(".java")) copyFileSync("native/" + f, pkgDir + "/" + f);
  console.log("Native calls and alarms added:", readdirSync("native").join(", "));
}
writeFileSync(pkgDir + "/MainActivity.java", `package ${appId};

import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebView;
import com.getcapacitor.BridgeActivity;
import com.getcapacitor.BridgeWebViewClient;
import java.io.InputStream;
import java.util.HashMap;
import java.util.Map;

public class MainActivity extends BridgeActivity {
  @Override
  public void onCreate(Bundle savedInstanceState) {
    ${OFFICE ? "" : "registerPlugin(AlarmPlugin.class);"}
    super.onCreate(savedInstanceState);
    // File downloads (reports, documents, pictures): open them in the phone's browser, which saves them.
    bridge.getWebView().setDownloadListener((url, userAgent, disposition, mime, length) -> {
      if (url == null || !url.startsWith("http")) return;
      try { startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(url))); } catch (Exception ignored) {}
    });
    bridge.setWebViewClient(new BridgeWebViewClient(bridge) {
      @Override
      public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest request) {
        Uri u = request.getUrl();
        String path = u.getPath();
        Map<String, String> rh = request.getRequestHeaders();
        boolean ranged = rh != null && (rh.containsKey("Range") || rh.containsKey("range"));
        if ("GET".equals(request.getMethod()) && !ranged && "offic8.anzadrian01.workers.dev".equals(u.getHost()) && path != null && !path.contains("..")
            && path.startsWith("/m/themes/") && (path.endsWith(".mp4") || path.endsWith(".m4a") || path.endsWith(".jpg") || path.endsWith(".png") || path.endsWith(".webp"))) {
          try {
            InputStream in = getAssets().open("public" + path);
            String mime = path.endsWith(".mp4") ? "video/mp4" : path.endsWith(".m4a") ? "audio/mp4" : path.endsWith(".jpg") ? "image/jpeg" : path.endsWith(".png") ? "image/png" : path.endsWith(".webp") ? "image/webp" : "application/octet-stream";
            Map<String, String> h = new HashMap<>();
            h.put("Access-Control-Allow-Origin", "*");
            h.put("Cache-Control", "no-cache");
            return new WebResourceResponse(mime, null, 200, "OK", h, in);
          } catch (Exception e) {
            // Not bundled: load it from the web.
          }
        }
        return super.shouldInterceptRequest(view, request);
      }
    });
  }
}
`);
console.log("MainActivity: bundled videos and voice clips are served from the APK");
