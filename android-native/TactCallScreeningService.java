package com.ajmeroli.taskpulse;

// TactNote · declines incoming calls while a meeting is being recorded (network then forwards them).
// Created by Ajmeroli for SSKL
import android.content.Context;
import android.content.SharedPreferences;
import android.net.Uri;
import android.os.Build;
import android.telecom.Call;
import android.telecom.CallScreeningService;
import org.json.JSONArray;
import org.json.JSONObject;

public class TactCallScreeningService extends CallScreeningService {

    @Override
    public void onScreenCall(Call.Details details) {
        CallResponse response = new CallResponse.Builder().build();   // default: let the call ring
        try {
            boolean incoming = Build.VERSION.SDK_INT < 29 || details.getCallDirection() == Call.Details.DIRECTION_INCOMING;
            SharedPreferences p = getSharedPreferences(MeetingModePlugin.PREFS, Context.MODE_PRIVATE);
            boolean active = p.getLong("active_until", 0L) > System.currentTimeMillis();
            Uri h = details.getHandle();
            String num = h != null ? h.getSchemeSpecificPart() : "";
            if (incoming && active && !isVip(p, num)) {
                response = new CallResponse.Builder()
                        .setDisallowCall(true)
                        .setRejectCall(true)
                        .setSkipCallLog(false)
                        .setSkipNotification(false)
                        .build();
                JSONArray arr = new JSONArray(p.getString("blocked", "[]"));
                JSONObject o = new JSONObject();
                o.put("number", num);
                o.put("time", System.currentTimeMillis());
                arr.put(o);
                p.edit().putString("blocked", arr.toString()).apply();
            }
        } catch (Exception e) {
            response = new CallResponse.Builder().build();   // on any error never block a call
        }
        respondToCall(details, response);
    }

    private static String last10(String s) {
        String d = s == null ? "" : s.replaceAll("[^0-9]", "");
        return d.length() > 10 ? d.substring(d.length() - 10) : d;
    }

    private static boolean isVip(SharedPreferences p, String num) throws Exception {
        String n = last10(num);
        if (n.isEmpty()) return false;
        JSONArray v = new JSONArray(p.getString("vip", "[]"));
        for (int i = 0; i < v.length(); i++) {
            if (n.equals(last10(v.optString(i)))) return true;
        }
        return false;
    }
}
