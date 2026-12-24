package com.ajmeroli.taskpulse;

// TactNote · Meeting mode bridge between the app (JavaScript) and Android. Created by Ajmeroli for SSKL
import android.app.role.RoleManager;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.net.Uri;
import android.os.Build;
import androidx.activity.result.ActivityResult;
import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.ActivityCallback;
import com.getcapacitor.annotation.CapacitorPlugin;

@CapacitorPlugin(name = "MeetingMode")
public class MeetingModePlugin extends Plugin {
    static final String PREFS = "tactnote_meeting";

    private SharedPreferences prefs() {
        return getContext().getSharedPreferences(PREFS, Context.MODE_PRIVATE);
    }

    private boolean roleHeld() {
        if (Build.VERSION.SDK_INT < 29) return false;
        RoleManager rm = (RoleManager) getContext().getSystemService(Context.ROLE_SERVICE);
        return rm != null && rm.isRoleAvailable(RoleManager.ROLE_CALL_SCREENING) && rm.isRoleHeld(RoleManager.ROLE_CALL_SCREENING);
    }

    @PluginMethod
    public void status(PluginCall call) {
        JSObject r = new JSObject();
        r.put("supported", Build.VERSION.SDK_INT >= 29);
        r.put("roleHeld", roleHeld());
        r.put("activeUntil", prefs().getLong("active_until", 0L));
        call.resolve(r);
    }

    @PluginMethod
    public void requestRole(PluginCall call) {
        if (Build.VERSION.SDK_INT < 29) {
            call.reject("Call screening needs Android 10 or newer");
            return;
        }
        if (roleHeld()) {
            JSObject r = new JSObject();
            r.put("roleHeld", true);
            call.resolve(r);
            return;
        }
        RoleManager rm = (RoleManager) getContext().getSystemService(Context.ROLE_SERVICE);
        Intent i = rm.createRequestRoleIntent(RoleManager.ROLE_CALL_SCREENING);
        startActivityForResult(call, i, "roleResult");
    }

    @ActivityCallback
    private void roleResult(PluginCall call, ActivityResult result) {
        if (call == null) return;
        JSObject r = new JSObject();
        r.put("roleHeld", roleHeld());
        call.resolve(r);
    }

    /** active=true starts Meeting mode for `minutes` (the app renews it while recording; it lapses by itself if the app dies). */
    @PluginMethod
    public void setActive(PluginCall call) {
        Boolean active = call.getBoolean("active", false);
        Integer minutes = call.getInt("minutes", 20);
        long until = (active != null && active) ? System.currentTimeMillis() + (minutes == null ? 20 : minutes) * 60000L : 0L;
        prefs().edit().putLong("active_until", until).apply();
        JSObject r = new JSObject();
        r.put("activeUntil", until);
        call.resolve(r);
    }

    @PluginMethod
    public void setVip(PluginCall call) {
        JSArray arr = call.getArray("numbers", new JSArray());
        prefs().edit().putString("vip", arr == null ? "[]" : arr.toString()).apply();
        call.resolve();
    }

    @PluginMethod
    public void getBlocked(PluginCall call) {
        JSObject r = new JSObject();
        JSArray arr;
        try {
            arr = new JSArray(prefs().getString("blocked", "[]"));
        } catch (Exception e) {
            arr = new JSArray();
        }
        r.put("calls", arr);
        call.resolve(r);
    }

    @PluginMethod
    public void clearBlocked(PluginCall call) {
        prefs().edit().putString("blocked", "[]").apply();
        call.resolve();
    }

    /** Opens the phone dialer with a code filled in (e.g. **67*number#). The user taps Call. */
    @PluginMethod
    public void openDialer(PluginCall call) {
        String code = call.getString("code", "");
        Intent i = new Intent(Intent.ACTION_DIAL, Uri.parse("tel:" + Uri.encode(code)));
        i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
        getContext().startActivity(i);
        call.resolve();
    }
}
