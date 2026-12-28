package com.ajmeroli.taskpulse;

import android.os.Bundle;
import com.getcapacitor.BridgeActivity;

public class MainActivity extends BridgeActivity {
    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(MeetingModePlugin.class);   // TactNote Meeting mode
        super.onCreate(savedInstanceState);
    }
}
