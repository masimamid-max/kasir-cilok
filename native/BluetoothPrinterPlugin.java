package com.kasircilok.app;

import android.Manifest;
import android.annotation.SuppressLint;
import android.bluetooth.BluetoothAdapter;
import android.bluetooth.BluetoothDevice;
import android.bluetooth.BluetoothSocket;
import android.os.Build;
import android.util.Base64;

import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.PermissionState;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import com.getcapacitor.annotation.Permission;
import com.getcapacitor.annotation.PermissionCallback;

import java.io.OutputStream;
import java.lang.reflect.Method;
import java.util.Set;
import java.util.UUID;

@CapacitorPlugin(
    name = "BluetoothPrinter",
    permissions = {
        @Permission(
            alias = "bluetooth",
            strings = {
                Manifest.permission.BLUETOOTH_CONNECT,
                Manifest.permission.BLUETOOTH_SCAN
            }
        )
    }
)
public class BluetoothPrinterPlugin extends Plugin {
    private static final UUID SPP_UUID = UUID.fromString("00001101-0080-1000-8000-00805F9B34FB");

    private boolean hasBluetoothPermission() {
        if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.S) {
            return getPermissionState("bluetooth") == PermissionState.GRANTED;
        }
        return true;
    }

    @PermissionCallback
    private void bluetoothPermsCallback(PluginCall call) {
        if (hasBluetoothPermission()) {
            if ("listPairedPrinters".equals(call.getMethodName())) {
                listPairedPrinters(call);
            } else if ("printBase64".equals(call.getMethodName())) {
                printBase64(call);
            } else {
                call.resolve();
            }
        } else {
            call.reject("Izin Bluetooth ditolak. Aktifkan izin Perangkat Sekitar (Nearby Devices) di Pengaturan HP.");
        }
    }

    @SuppressLint("MissingPermission")
    @PluginMethod
    public void listPairedPrinters(PluginCall call) {
        if (!hasBluetoothPermission()) {
            requestPermissionForAlias("bluetooth", call, "bluetoothPermsCallback");
            return;
        }
        BluetoothAdapter adapter = BluetoothAdapter.getDefaultAdapter();
        if (adapter == null) {
            call.reject("Perangkat tidak memiliki Bluetooth.");
            return;
        }
        if (!adapter.isEnabled()) {
            call.reject("Bluetooth HP belum dinyalakan.");
            return;
        }
        Set<BluetoothDevice> paired = adapter.getBondedDevices();
        JSArray arr = new JSArray();
        if (paired != null) {
            for (BluetoothDevice d : paired) {
                JSObject obj = new JSObject();
                obj.put("name", d.getName() != null ? d.getName() : "Printer");
                obj.put("address", d.getAddress());
                arr.put(obj);
            }
        }
        JSObject ret = new JSObject();
        ret.put("devices", arr);
        call.resolve(ret);
    }

    @SuppressLint("MissingPermission")
    private BluetoothSocket connectWithFallback(BluetoothDevice device) throws Exception {
        Exception lastEx = null;

        try {
            BluetoothSocket s1 = device.createRfcommSocketToServiceRecord(SPP_UUID);
            s1.connect();
            return s1;
        } catch (Exception e1) {
            lastEx = e1;
        }

        try {
            BluetoothSocket s2 = device.createInsecureRfcommSocketToServiceRecord(SPP_UUID);
            s2.connect();
            return s2;
        } catch (Exception e2) {
            lastEx = e2;
        }

        try {
            Method m = device.getClass().getMethod("createRfcommSocket", int.class);
            BluetoothSocket s3 = (BluetoothSocket) m.invoke(device, 1);
            s3.connect();
            return s3;
        } catch (Exception e3) {
            lastEx = e3;
        }

        throw lastEx;
    }

    @SuppressLint("MissingPermission")
    @PluginMethod
    public void printBase64(PluginCall call) {
        if (!hasBluetoothPermission()) {
            requestPermissionForAlias("bluetooth", call, "bluetoothPermsCallback");
            return;
        }
        String address = call.getString("address");
        String base64 = call.getString("base64");
        if (address == null || address.isEmpty() || base64 == null || base64.isEmpty()) {
            call.reject("Alamat printer dan data struk wajib diisi.");
            return;
        }

        new Thread(() -> {
            BluetoothSocket socket = null;
            OutputStream os = null;
            try {
                BluetoothAdapter adapter = BluetoothAdapter.getDefaultAdapter();
                if (adapter == null || !adapter.isEnabled()) {
                    call.reject("Bluetooth HP belum aktif.");
                    return;
                }
                adapter.cancelDiscovery();
                BluetoothDevice device = adapter.getRemoteDevice(address);
                socket = connectWithFallback(device);

                byte[] bytes = Base64.decode(base64, Base64.DEFAULT);
                os = socket.getOutputStream();
                int chunk = 256;
                for (int i = 0; i < bytes.length; i += chunk) {
                    int len = Math.min(chunk, bytes.length - i);
                    os.write(bytes, i, len);
                    os.flush();
                    Thread.sleep(20);
                }
                Thread.sleep(800);
                os.close();
                socket.close();
                call.resolve();
            } catch (Exception e) {
                try { if (os != null) os.close(); } catch (Exception ignored) {}
                try { if (socket != null) socket.close(); } catch (Exception ignored) {}
                call.reject("Gagal cetak Bluetooth: " + e.getMessage());
            }
        }).start();
    }
}
