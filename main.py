# -*- coding: utf-8 -*-
"""Census Report 2027 - Offline Android application (UI)."""
import threading
from datetime import datetime
from pathlib import Path

from kivy.app import App
from kivy.lang import Builder
from kivy.clock import Clock
from kivy.metrics import dp
from kivy.utils import platform
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.button import Button

from engine import APP_TITLE, build_report_from_bytes, make_xlsx, make_pdf

KV = r"""
#:import dp kivy.metrics.dp
BoxLayout:
    orientation: "vertical"
    padding: dp(14)
    spacing: dp(10)
    canvas.before:
        Color:
            rgba: 0.95, 0.97, 0.99, 1
        Rectangle:
            pos: self.pos
            size: self.size
    BoxLayout:
        size_hint_y: None
        height: dp(58)
        orientation: "vertical"
        Label:
            text: "[b]Census Report 2027[/b]"
            markup: True
            color: 0.08, 0.22, 0.38, 1
            font_size: "23sp"
        Label:
            text: "Offline Daily Monitoring"
            color: 0.3, 0.38, 0.46, 1
            font_size: "13sp"
    Button:
        text: "SELECT CENSUS EXCEL FILE"
        size_hint_y: None
        height: dp(52)
        background_normal: ""
        background_color: 0.10, 0.31, 0.52, 1
        on_release: app.pick_excel()
    Label:
        id: file_label
        text: "No Excel file selected"
        size_hint_y: None
        height: dp(38)
        color: 0.22, 0.28, 0.34, 1
        text_size: self.width, None
        halign: "center"
    Button:
        text: "GENERATE REPORTS"
        size_hint_y: None
        height: dp(52)
        background_normal: ""
        background_color: 0.12, 0.48, 0.31, 1
        on_release: app.generate_reports()
    Label:
        id: status
        text: "Select the daily Excel workbook to begin."
        size_hint_y: None
        height: dp(42)
        color: 0.18, 0.25, 0.31, 1
        text_size: self.width, None
        halign: "center"
    BoxLayout:
        size_hint_y: None
        height: dp(42)
        Label:
            text: "[b]Report Preview[/b]"
            markup: True
            color: 0.08, 0.22, 0.38, 1
            halign: "left"
        Button:
            text: "SHARE LATEST"
            size_hint_x: None
            width: dp(125)
            on_release: app.share_latest()
    ScrollView:
        do_scroll_x: True
        GridLayout:
            id: preview
            cols: 1
            size_hint_y: None
            height: self.minimum_height
            spacing: dp(3)
            padding: dp(3)
    Label:
        text: "Reports are saved inside the app. Use SHARE LATEST to export them."
        size_hint_y: None
        height: dp(32)
        color: 0.35, 0.40, 0.46, 1
        font_size: "11sp"
"""

class CensusApp(App):
    def build(self):
        self.title=APP_TITLE
        self.selected_bytes=None; self.selected_name=""; self.latest_files=[]
        self.output_dir=Path(self.user_data_dir)/"Census report 2027"
        self.output_dir.mkdir(parents=True,exist_ok=True)
        self.root=Builder.load_string(KV)
        return self.root

    def message(self,title,msg):
        box=BoxLayout(orientation="vertical",padding=dp(12),spacing=dp(10))
        box.add_widget(Label(text=msg))
        btn=Button(text="OK",size_hint_y=None,height=dp(44))
        pop=Popup(title=title,content=box,size_hint=(.88,.42))
        btn.bind(on_release=pop.dismiss); box.add_widget(btn); pop.open()

    def pick_excel(self):
        if platform=="android":
            try:
                from jnius import autoclass
                from android import activity
                PythonActivity=autoclass("org.kivy.android.PythonActivity")
                Intent=autoclass("android.content.Intent")
                intent=Intent(Intent.ACTION_OPEN_DOCUMENT)
                intent.addCategory(Intent.CATEGORY_OPENABLE)
                intent.setType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                activity.unbind(on_activity_result=self._on_activity_result)
                activity.bind(on_activity_result=self._on_activity_result)
                PythonActivity.mActivity.startActivityForResult(intent,4817)
            except Exception as e: self.message("File picker",str(e))
        else:
            self.message("Android build","Use the Android APK to select files from your phone.")

    def _on_activity_result(self,request_code,result_code,intent):
        if request_code!=4817 or intent is None: return
        try:
            from jnius import autoclass
            PythonActivity=autoclass("org.kivy.android.PythonActivity")
            resolver=PythonActivity.mActivity.getContentResolver()
            uri=intent.getData()
            stream=resolver.openInputStream(uri)
            out=autoclass("java.io.ByteArrayOutputStream")()
            from jnius import jarray
            buf=jarray("b",[0]*8192)
            while True:
                n=stream.read(buf)
                if n<0: break
                out.write(buf,0,n)
            stream.close()
            self.selected_bytes=bytes(out.toByteArray())
            self.selected_name=str(uri.getLastPathSegment() or "Selected Excel workbook")
            self.root.ids.file_label.text=self.selected_name
            self.root.ids.status.text="Workbook selected. Tap GENERATE REPORTS."
        except Exception as e: self.message("File error",str(e))

    def generate_reports(self):
        if not self.selected_bytes:
            self.message("Select Excel","Please select the daily Census Excel workbook first."); return
        self.root.ids.status.text="Processing workbook…"
        threading.Thread(target=self._generate_worker,daemon=True).start()

    def _generate_worker(self):
        try:
            rows,sync_date,missing=build_report_from_bytes(self.selected_bytes)
            dt=datetime.now(); stamp=dt.strftime("%d-%m-%Y_%H%M%S")
            xlsx=self.output_dir/f"Census_Report_{stamp}.xlsx"
            pdf=self.output_dir/f"Census_Report_{stamp}.pdf"
            suffix=1
            while xlsx.exists() or pdf.exists():
                suffix+=1
                xlsx=self.output_dir/f"Census_Report_{stamp}_{suffix:02d}.xlsx"
                pdf=self.output_dir/f"Census_Report_{stamp}_{suffix:02d}.pdf"
            make_xlsx(rows,xlsx,dt,sync_date,missing); make_pdf(rows,pdf,dt,sync_date,missing)
            self.latest_files=[str(xlsx),str(pdf)]
            Clock.schedule_once(lambda *_: self._show_results(rows,sync_date,missing,xlsx,pdf),0)
        except Exception as e:
            msg=str(e) or e.__class__.__name__
            Clock.schedule_once(lambda *_: self._error(msg),0)

    def _show_results(self,rows,sync_date,missing,xlsx,pdf):
        self.root.ids.status.text=f"Reports generated | Data sync: {sync_date}"
        self.root.ids.preview.clear_widgets()
        for r in rows:
            line=[]
            for k in ("S.No","Charge Name","EBs Not Started","EBs Not Started %","EBs Started %"):
                v=r.get(k,"")
                if "%" in k: v=f"{float(v or 0):.1f}%"
                line.append(str(v))
            self.root.ids.preview.add_widget(Label(text="   |   ".join(line),size_hint_y=None,height=dp(36),
                color=(.08,.20,.31,1),font_size="12sp",halign="left",valign="middle"))
        msg=f"Created:\n{xlsx.name}\n{pdf.name}"
        if missing:
            msg+="\n\nWARNING - no source row found for:\n"+"\n".join(missing)
            self.root.ids.status.text=f"WARNING: {len(missing)} charge(s) missing | Data sync: {sync_date}"
        self.message("Report ready",msg)

    def _error(self,msg):
        self.root.ids.status.text="Unable to generate report."
        self.message("Report error",msg)

    def share_latest(self):
        if not self.latest_files:
            self.message("No report","Generate a report first."); return
        if platform != "android":
            self.message("Reports saved","\n".join(self.latest_files)); return
        try:
            from jnius import autoclass, jarray
            PythonActivity=autoclass("org.kivy.android.PythonActivity")
            BuildVersion=autoclass("android.os.Build$VERSION")
            if BuildVersion.SDK_INT < 29:
                self.message("Android version","Saving directly to Downloads requires Android 10 or newer.")
                return
            ContentValues=autoclass("android.content.ContentValues")
            MediaStore=autoclass("android.provider.MediaStore")
            resolver=PythonActivity.mActivity.getContentResolver()
            downloads=MediaStore.Downloads.EXTERNAL_CONTENT_URI
            saved=[]
            for p in self.latest_files:
                path=Path(p)
                values=ContentValues()
                values.put("_display_name",path.name)
                values.put("mime_type","application/pdf" if path.suffix.lower()==".pdf" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                values.put("relative_path","Download/Census Report 2027")
                uri=resolver.insert(downloads,values)
                if uri is None:
                    raise RuntimeError("Android could not create a file in Downloads.")
                stream=resolver.openOutputStream(uri)
                raw=path.read_bytes()
                java_bytes=jarray("b",[b if b < 128 else b-256 for b in raw])
                stream.write(java_bytes)
                stream.flush()
                stream.close()
                saved.append(path.name)
            self.message("Export complete","Saved to Downloads/Census Report 2027:\n"+"\n".join(saved))
        except Exception as e:
            self.message("Export error",f"Could not export reports to Downloads: {e}\nThe originals remain safely stored inside the app.")

if __name__=="__main__":
    CensusApp().run()
