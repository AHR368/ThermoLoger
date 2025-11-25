# main.py
# Kivy app: Arduino Serial -> Excel
# Desktop: uses pyserial
# Android: uses pyjnius + external USB-Serial library (user must include in APK)
#
# Features:
# - Connect / Disconnect
# - Wait for trigger ("File created and data written.")
# - Fetch log by sending 'l'
# - Parse lines containing "Temp" and "Humidity"
# - Preview rows in UI
# - Export .xlsx using openpyxl

from kivy.config import Config
Config.set('graphics', 'width', '900')
Config.set('graphics', 'height', '680')

from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.lang import Builder
from kivy.clock import Clock
from kivy.properties import StringProperty, ListProperty, BooleanProperty
import threading
import sys
import os
import time
import traceback

# Desktop serial
try:
    import serial
    from serial.tools import list_ports
except Exception:
    serial = None

# Excel writer
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

KV = '''
<RootWidget>:
    orientation: 'vertical'
    padding: 12
    spacing: 8

    BoxLayout:
        size_hint_y: None
        height: 40
        spacing: 8
        Label:
            text: "Baud:"
            size_hint_x: None
            width: 60
            halign: 'left'
        TextInput:
            id: baud
            text: root.baud_str
            size_hint_x: None
            width: 120
            input_filter: 'int'
        Button:
            id: connectBtn
            text: root.connect_btn_text
            on_release: root.on_connect_pressed()
            disabled: root.connect_disabled
        Button:
            id: disconnectBtn
            text: "Disconnect"
            on_release: root.on_disconnect_pressed()
            disabled: root.disconnect_disabled
        Button:
            id: waitBtn
            text: "Wait for trigger"
            on_release: root.on_wait_trigger()
            disabled: root.wait_disabled
        Button:
            id: fetchBtn
            text: "Fetch log (send 'l')"
            on_release: root.on_fetch()
            disabled: root.fetch_disabled
        Button:
            id: exportBtn
            text: "Export Excel"
            on_release: root.on_export()
            disabled: root.export_disabled
    Label:
        id: status
        text: root.status_text
        size_hint_y: None
        height: 22
        color: (0,0,0,1)
    Label:
        text: "Console"
        size_hint_y: None
        height: 28
    ScrollView:
        size_hint_y: 0.35
        do_scroll_x: False
        do_scroll_y: True
        GridLayout:
            id: log_container
            cols: 1
            size_hint_y: None
            height: self.minimum_height
    Label:
        text: "Parsed rows"
        size_hint_y: None
        height: 28
    ScrollView:
        do_scroll_x: False
        do_scroll_y: True
        GridLayout:
            id: preview_container
            cols: 1
            size_hint_y: None
            height: self.minimum_height
'''

class RootWidget(BoxLayout):
    status_text = StringProperty("Not connected")
    baud_str = StringProperty("9600")
    connect_btn_text = StringProperty("Connect")
    parsed_rows = ListProperty([])
    connect_disabled = BooleanProperty(False)
    disconnect_disabled = BooleanProperty(True)
    wait_disabled = BooleanProperty(True)
    fetch_disabled = BooleanProperty(True)
    export_disabled = BooleanProperty(True)

    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.app = App.get_running_app()
        self.serial_thread = None
        self._stop_read = threading.Event()
        self._read_lock = threading.Lock()

        # Serial objects for desktop
        self._pyserial = None
        self._serial_port_obj = None

        # Android placeholders
        self.is_android = (sys.platform == 'android')
        if self.is_android:
            # lazy import pyjnius when needed
            pass

        # internal buffer
        self._line_buffer = ""
        self._incoming_lines = []
        self._line_listeners = []  # functions to call for each incoming line

        # Start periodic UI refresh
        Clock.schedule_interval(self._flush_incoming_lines_to_log, 0.2)

    # ---------- Logging UI ----------
    def _append_log(self, text):
        cont = self.ids.log_container
        from kivy.uix.label import Label
        lbl = Label(text=text, size_hint_y=None, height=20, halign='left', valign='middle')
        lbl.text_size = (self.width - 40, None)
        cont.add_widget(lbl)
        # keep last ~200 lines
        if len(cont.children) > 400:
            cont.remove_widget(cont.children[-1])

    def _flush_incoming_lines_to_log(self, dt):
        while True:
            try:
                line = self._incoming_lines.pop(0)
            except IndexError:
                break
            self._append_log(line)

    def _on_incoming_line(self, line):
        # store for UI and also route to listeners
        self._incoming_lines.append(line)
        for fn in list(self._line_listeners):
            try:
                fn(line)
            except Exception:
                traceback.print_exc()

    # ---------- Serial: Desktop (pyserial) ----------
    def desktop_list_ports(self):
        if serial is None:
            return []
        return list(list_ports.comports())

    def desktop_open(self, baud):
        if serial is None:
            self._append_log("pyserial not installed on this platform.")
            return False
        # pop up a small selection if multiple ports
        ports = self.desktop_list_ports()
        if not ports:
            self._append_log("No serial ports detected on the system.")
            return False
        # choose first or the port with "Arduino" in description
        chosen = None
        for p in ports:
            if 'Arduino' in (p.description or ''):
                chosen = p
                break
        if chosen is None:
            chosen = ports[0]
        try:
            self._serial_port_obj = serial.Serial(chosen.device, baudrate=baud, timeout=0.1)
            self._pyserial = self._serial_port_obj
            self._append_log(f"Opened desktop serial port: {chosen.device} @ {baud}")
            # start read thread
            self._stop_read.clear()
            self.serial_thread = threading.Thread(target=self._desktop_read_loop, daemon=True)
            self.serial_thread.start()
            return True
        except Exception as e:
            self._append_log(f"Error opening serial: {e}")
            return False

    def _desktop_read_loop(self):
        while not self._stop_read.is_set() and self._serial_port_obj:
            try:
                data = self._serial_port_obj.read(512)
                if data:
                    try:
                        s = data.decode('utf-8', errors='replace')
                    except Exception:
                        s = str(data)
                    # split lines
                    lines = s.replace('\r','').split('\n')
                    for L in lines:
                        L = L.strip()
                        if L:
                            self._on_incoming_line(L)
                else:
                    time.sleep(0.01)
            except Exception as e:
                self._append_log("Desktop read error: " + str(e))
                break
        self._append_log("Desktop read loop ended")

    def desktop_write(self, b):
        if self._serial_port_obj and self._serial_port_obj.is_open:
            try:
                self._serial_port_obj.write(b)
                self._append_log("Sent: " + repr(b))
            except Exception as e:
                self._append_log("Write error: " + str(e))

    def desktop_close(self):
        try:
            self._stop_read.set()
            if self._serial_port_obj:
                self._serial_port_obj.close()
                self._serial_port_obj = None
            self._append_log("Desktop port closed")
        except Exception as e:
            self._append_log("Error closing desktop port: " + str(e))

    # ---------- Android USB-Serial (pyjnius) ----------
    # NOTE: This code expects an Android USB-Serial Java library to be included in the APK (AAR/JAR).
    # The implementation below demonstrates how to call into common libs; you must adapt imports
    # and include the matching library in your buildozer.spec or APK packaging.
    def android_init(self):
        # lazy import
        try:
            from jnius import autoclass, cast
            self._autoclass = autoclass
            self._cast = cast
            self._append_log("pyjnius available on Android.")
        except Exception as e:
            self._append_log("pyjnius not available: " + str(e))
            self._autoclass = None

    def android_list_and_open_ch340(self, baud):
        # This function is a best-effort example. You must include a Java USB-Serial library.
        # Common library packages: 'com.hoho.usbserial' (usb-serial-for-android) or other forks.
        try:
            if not hasattr(self, '_autoclass'):
                self.android_init()
            if not self._autoclass:
                return False
            Context = self._autoclass('org.kivy.android.PythonActivity').mActivity
            UsbManager = self._autoclass('android.hardware.usb.UsbManager')
            activity = Context
            usb_mgr = activity.getSystemService(Context.USB_SERVICE or 'usb')
            # Use UsbManager.getDeviceList() and find CH340 by VID/PID
            device_list = usb_mgr.getDeviceList()  # java.util.HashMap
            it = device_list.values().iterator()
            found_device = None
            while it.hasNext():
                dev = it.next()
                vid = dev.getVendorId()
                pid = dev.getProductId()
                # CH340 typical VID/PID
                if vid == 0x1A86 and pid == 0x7523:
                    found_device = dev
                    break
            if not found_device:
                self._append_log("No CH340 device found via UsbManager.")
                return False

            # Request permission (create a PendingIntent). This will pop a dialog
            PendingIntent = self._autoclass('android.app.PendingIntent')
            Intent = self._autoclass('android.content.Intent')
            pi = PendingIntent.getBroadcast(activity, 0, Intent('com.example.USB_PERMISSION'), 0)
            usb_mgr.requestPermission(found_device, pi)
            self._append_log("Requested USB permission for device. Grant it and then press Fetch.")
            # You would then use a Java USB-serial library's Prober/Driver to open the device.
            # Example (pseudo):
            # UsbSerialProber = autoclass('com.hoho.usbserial.driver.UsbSerialProber')
            # prober = UsbSerialProber.getDefaultProber()
            # driver = prober.probeDevice(found_device)
            # ports = driver.getPorts()
            # port = ports.get(0)
            # conn = usb_mgr.openDevice(found_device)
            # serial_port = port.open(conn)
            # serial_port.setParameters(baud, 8, 1, 0)
            # Then read from its InputStream on a background thread.
            #
            # Because package names and APIs differ between libraries, include the desired
            # library in your APK and adapt the calls above to its classes.
            return True
        except Exception as e:
            self._append_log("Android open error: " + str(e))
            traceback.print_exc()
            return False

    # ---------- Public UI actions ----------
    def on_connect_pressed(self):
        baud = int(self.ids.baud.text or "9600")
        if self.is_android:
            ok = self.android_list_and_open_ch340(baud)
            if ok:
                self.status_text = "Android: requested permission; waiting"
                self.connect_disabled = True
                self.disconnect_disabled = False
                self.wait_disabled = False
                self.fetch_disabled = True
            else:
                self.status_text = "Android: not connected"
        else:
            ok = self.desktop_open(baud)
            if ok:
                self.status_text = f"Connected (desktop) @ {baud}"
                self.connect_disabled = True
                self.disconnect_disabled = False
                self.wait_disabled = False
                self.fetch_disabled = True
            else:
                self.status_text = "Connect failed"

    def on_disconnect_pressed(self):
        if self.is_android:
            # TODO: implement android close if you opened a Java serial_port
            self.status_text = "Android: closed"
        else:
            self.desktop_close()
            self.status_text = "Disconnected"
        self.connect_disabled = False
        self.disconnect_disabled = True
        self.wait_disabled = True
        self.fetch_disabled = True
        self.export_disabled = True
        self.parsed_rows = []
        self.ids.preview_container.clear_widgets()

    def on_wait_trigger(self):
        # add a listener that resolves once trigger line found
        trigger_text = "File created and data written."

        def on_line(line):
            if trigger_text in line:
                self._append_log("Trigger detected: " + trigger_text)
                # enable fetch
                self.fetch_disabled = False
                self.wait_disabled = True
                # remove listener
                try:
                    self._line_listeners.remove(on_line)
                except:
                    pass

        self._line_listeners.append(on_line)
        self._append_log("Waiting for trigger...")

    def on_fetch(self):
        # send 'l', collect lines until end marker, parse
        end_marker = '--- END OF FILE ---'
        collected = []

        def on_line(line):
            collected.append(line)
            if end_marker in line:
                # stop listening
                try:
                    self._line_listeners.remove(on_line)
                except:
                    pass
                # parse
                rows = self.parse_lines(collected)
                self.parsed_rows = rows
                self.show_preview(rows)
                if rows:
                    self.export_disabled = False
                    self._append_log(f"Parsed {len(rows)} rows.")
                else:
                    self._append_log("No parsable rows found.")

        self._line_listeners.append(on_line)

        # write 'l'
        if self.is_android:
            # Android: the serial port write must be implemented via Java serial object
            # TODO: implement write using the Java serial_port instance once you include library
            self._append_log("Android: sent 'l' (please ensure your Java serial open code writes a byte 'l').")
        else:
            self.desktop_write(b'l')

        self._append_log("Fetching... (waiting for end marker)")

    def parse_lines(self, lines):
        parsed = []
        for line in lines:
            try:
                if 'Temp' in line and 'Humidity' in line:
                    parts = [p.strip() for p in line.split(',')]
                    ts = parts[0]
                    tempPart = next((p for p in parts[1:] if 'Temp' in p), '')
                    humPart = next((p for p in parts[1:] if 'Humidity' in p), '')
                    def extract_num(s):
                        s = s.split(':')[-1]
                        s = s.replace('C','').replace('°','').replace('%','').strip()
                        try:
                            return float(s)
                        except:
                            return None
                    t = extract_num(tempPart)
                    h = extract_num(humPart)
                    if t is not None and h is not None:
                        parsed.append({'ts': ts, 'temp': t, 'hum': h})
            except Exception:
                pass
        return parsed

    def show_preview(self, rows):
        cont = self.ids.preview_container
        from kivy.uix.gridlayout import GridLayout
        from kivy.uix.label import Label
        cont.clear_widgets()
        if not rows:
            cont.add_widget(Label(text="(no rows parsed)"))
            return
        # simple table
        header = GridLayout(cols=4, size_hint_y=None, height=30)
        header.add_widget(Label(text="#"))
        header.add_widget(Label(text="Timestamp"))
        header.add_widget(Label(text="Temp (°C)"))
        header.add_widget(Label(text="Humidity (%)"))
        cont.add_widget(header)
        for i, r in enumerate(rows):
            row = GridLayout(cols=4, size_hint_y=None, height=24)
            row.add_widget(Label(text=str(i+1)))
            row.add_widget(Label(text=str(r['ts'])))
            row.add_widget(Label(text=str(r['temp'])))
            row.add_widget(Label(text=str(r['hum'])))
            cont.add_widget(row)

    def on_export(self):
        if not self.parsed_rows:
            self._append_log("No rows to export")
            return
        try:
            path = self.save_excel(self.parsed_rows)
            self._append_log("Excel saved: " + path)
        except Exception as e:
            self._append_log("Export failed: " + str(e))

    def save_excel(self, rows):
        wb = Workbook()
        ws = wb.active
        ws.title = "Log"
        headers = ["#", "Timestamp", "Temp (°C)", "Humidity (%)", "Utah", "Cumulative Utah"]
        ws.append(headers)
        for i, r in enumerate(rows):
            ws.append([i+1, r['ts'], r['temp'], r['hum'], None, None])
        # Add formulas in E and F
        for i in range(len(rows)):
            rnum = i + 2
            temp_cell = f"C{rnum}"
            utah_formula = f'=IF({temp_cell}="",0,IF({temp_cell}<1.111,0,IF({temp_cell}<2.222,0.5,IF({temp_cell}<8.889,1,IF({temp_cell}<12.222,0.5,IF({temp_cell}<15.556,0,IF({temp_cell}<18.333,-0.5,-1)))))))'
            ws[f"E{rnum}"] = utah_formula
            ws[f"F{rnum}"] = f"=SUM(E$2:E{rnum})"
        # autosize
        for col in range(1, 7):
            ws.column_dimensions[get_column_letter(col)].width = 18
        # save file
        if self.is_android:
            # store in app files dir
            from jnius import autoclass
            Environment = autoclass('android.os.Environment')
            activity = autoclass('org.kivy.android.PythonActivity').mActivity
            files_dir = activity.getExternalFilesDir(None).getAbsolutePath()
            filename = os.path.join(files_dir, "arduino_log.xlsx")
        else:
            filename = os.path.join(os.path.expanduser("~"), "arduino_log.xlsx")
        wb.save(filename)
        return filename


class SerialExcelApp(App):
    def build(self):
        Builder.load_string(KV)
        root = RootWidget()
        return root

if __name__ == '__main__':
    SerialExcelApp().run()
