import sqlite3, shutil, json
from datetime import datetime
from pathlib import Path
from PySide6.QtCore import Qt, QDateTime
from PySide6.QtGui import QColor
from PySide6.QtWidgets import *

DB_PATH = Path.home() / "AppData/Local/HSE Management System/database/hse.db"
PERMIT_TYPES = ["Cold Work","Hot Work","Confined Space","Working at Height","Excavation","Electrical / LOTO","Lifting","Radiography","Pressure Testing","Other"]
CERT_TYPES = ["Gas Test","Isolation / LOTO","Scaffold","Lifting","Electrical","Confined Space Entry","Other"]
STATUSES = ["Active","Suspended","Expired","Closed","Cancelled"]
EXTRA = {
 "permit_requester":"TEXT DEFAULT ''","operating_authority":"TEXT DEFAULT ''",
 "simops_involved":"INTEGER DEFAULT 0","simops_department":"TEXT DEFAULT ''",
 "simops_person":"TEXT DEFAULT ''","simops_status":"TEXT DEFAULT ''",
 "simops_date":"TEXT DEFAULT ''","simops_remarks":"TEXT DEFAULT ''",
 "certificate_required":"INTEGER DEFAULT 0","certificate_type":"TEXT DEFAULT ''",
 "attachment_path":"TEXT DEFAULT ''","ra_jsa_ref":"TEXT DEFAULT ''",
 "certificates_json":"TEXT DEFAULT '[]'","simops_json":"TEXT DEFAULT '[]'",
}

def conn():
    c=sqlite3.connect(str(DB_PATH)); c.row_factory=sqlite3.Row; return c

def ensure_columns():
    c=conn(); cols={r[1] for r in c.execute("PRAGMA table_info(ptw_permits)")}
    for k,v in EXTRA.items():
        if k not in cols: c.execute(f"ALTER TABLE ptw_permits ADD COLUMN {k} {v}")
    c.commit(); c.close()

def parse_dt(s):
    for f in ("%Y-%m-%d %H:%M","%Y-%m-%d %H:%M:%S","%Y-%m-%d"):
        try: return datetime.strptime(str(s)[:16] if " " in str(s) else str(s),f)
        except Exception: pass
    return None

def validity(row):
    start,end=parse_dt(row["planned_start"]),parse_dt(row["planned_end"])
    if not start or not end or end<=start: return "—",None
    now=datetime.now(); total=(end-start).total_seconds(); remain=(end-now).total_seconds()
    pct=max(0,min(100,remain/total*100))
    if remain<0: return "Expired",0
    h=int(remain//3600); m=int((remain%3600)//60)
    return f"{h}h {m}m ({pct:.0f}%)",pct

class PermitDialog(QDialog):
    def __init__(self,parent=None,row=None):
        super().__init__(parent); self.row=row; self.setWindowTitle("Edit Permit" if row else "Add Permit")
        self.resize(900,760); self.f={}
        outer=QVBoxLayout(self); scroll=QScrollArea(); scroll.setWidgetResizable(True)
        box=QWidget(); form=QFormLayout(box)
        def line(key,label):
            w=QLineEdit(); self.f[key]=w; form.addRow(label,w); return w
        def combo(key,label,items):
            w=QComboBox(); w.addItems(items); self.f[key]=w; form.addRow(label,w); return w
        line("permit_number","Permit No *"); line("original_permit_ref","Linked / Previous Permit No (if continuation)")
        line("work_description","Work Description *")
        line("location","Location / Area"); line("performing_company","Company / Contractor")
        combo("permit_type","Permit Type",PERMIT_TYPES)
        self.other_type=line("other_type","Other Permit Type"); self.other_type.setVisible(False)
        self.f["permit_type"].currentTextChanged.connect(lambda t:self.other_type.setVisible(t=="Other"))
        line("permit_requester","Permit Requester"); line("performing_authority","Performing Authority")
        line("operating_authority","Operating Authority"); line("permit_holder","Permit Holder")
        line("permit_issuer","Issuer / Area Authority")
        for key,label in [("planned_start","Start Date-Time"),("planned_end","End / Expiry Date-Time")]:
            w=QDateTimeEdit(QDateTime.currentDateTime()); w.setCalendarPopup(True); w.setDisplayFormat("yyyy-MM-dd HH:mm")
            self.f[key]=w; form.addRow(label,w)
        combo("status","Status",STATUSES); line("ra_jsa_ref","Risk Assessment / JSA Ref")
        self.simops=QCheckBox("SIMOPS / other department concurrence involved"); form.addRow(self.simops)
        self.simops_box=QGroupBox("SIMOPS Concurrence"); self.simops_layout=QVBoxLayout(self.simops_box)
        self.simops_rows=[]
        add_sim=QPushButton("+ Add Concurrence"); add_sim.clicked.connect(lambda:self.add_simops_row()); self.simops_layout.addWidget(add_sim)
        self.simops_box.setVisible(False); self.simops.toggled.connect(self.simops_box.setVisible); form.addRow(self.simops_box)
        self.cert=QCheckBox("Certificate required"); form.addRow(self.cert)
        self.cert_box=QGroupBox("Certificates"); self.cert_layout=QVBoxLayout(self.cert_box); self.cert_rows=[]
        add_cert=QPushButton("+ Add Certificate"); add_cert.clicked.connect(lambda:self.add_cert_row()); self.cert_layout.addWidget(add_cert)
        self.cert_box.setVisible(False); self.cert.toggled.connect(self.cert_box.setVisible); form.addRow(self.cert_box)
        att=QHBoxLayout(); self.f["attachment_path"]=QLineEdit(); b=QPushButton("Browse"); b.clicked.connect(self.browse)
        att.addWidget(self.f["attachment_path"]); att.addWidget(b); form.addRow("Attachment",att)
        self.f["notes"]=QTextEdit(); form.addRow("Remarks",self.f["notes"])
        scroll.setWidget(box); outer.addWidget(scroll)
        buttons=QDialogButtonBox(QDialogButtonBox.Save|QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.save); buttons.rejected.connect(self.reject); outer.addWidget(buttons)
        if row: self.load(row)
        if row and str(row["status"]).lower()=="active":
            self.setWindowTitle("View Permit (Active - Locked)")
            for w in self.f.values(): w.setEnabled(False)
            self.simops.setEnabled(False); self.cert.setEnabled(False)
            buttons.button(QDialogButtonBox.Save).setEnabled(False)
    def add_simops_row(self,data=None):
        data=data or {}; row=QWidget(); lay=QFormLayout(row); fields={}
        for k,label in [("department","Other Department"),("person","Concurrence Person"),("status","Concurrence Status"),("date","Concurrence Date"),("remarks","Remarks")]:
            w=QLineEdit(str(data.get(k,""))); fields[k]=w; lay.addRow(label,w)
        rm=QPushButton("Remove Concurrence"); lay.addRow(rm)
        entry=(row,fields); self.simops_rows.append(entry)
        rm.clicked.connect(lambda: (self.simops_rows.remove(entry), row.setParent(None)))
        self.simops_layout.insertWidget(self.simops_layout.count()-1,row)
    def add_cert_row(self,data=None):
        data=data or {}; row=QWidget(); lay=QFormLayout(row); fields={}
        w=QComboBox(); w.addItems(CERT_TYPES)
        if data.get("type") in CERT_TYPES: w.setCurrentText(data["type"])
        fields["type"]=w; lay.addRow("Certificate Type",w)
        for k,label in [("number","Certificate No / Ref"),("valid_until","Valid Until"),("responsible","Responsible Person"),("remarks","Remarks")]:
            w=QLineEdit(str(data.get(k,""))); fields[k]=w; lay.addRow(label,w)
        rm=QPushButton("Remove Certificate"); lay.addRow(rm)
        entry=(row,fields); self.cert_rows.append(entry)
        rm.clicked.connect(lambda: (self.cert_rows.remove(entry), row.setParent(None)))
        self.cert_layout.insertWidget(self.cert_layout.count()-1,row)
    def browse(self):
        p,_=QFileDialog.getOpenFileName(self,"Select Attachment")
        if p: self.f["attachment_path"].setText(p)
    def load(self,r):
        keys=set(r.keys())
        for k,w in self.f.items():
            if k not in keys: continue
            v=r[k] or ""
            if isinstance(w,QLineEdit): w.setText(str(v))
            elif isinstance(w,QTextEdit): w.setPlainText(str(v))
            elif isinstance(w,QComboBox):
                if w.findText(str(v))>=0: w.setCurrentText(str(v))
            elif isinstance(w,QDateTimeEdit):
                d=parse_dt(v)
                if d: w.setDateTime(QDateTime(d.year,d.month,d.day,d.hour,d.minute,0))
        if r["permit_type"] not in PERMIT_TYPES:
            self.f["permit_type"].setCurrentText("Other"); self.other_type.setText(r["permit_type"] or ""); self.other_type.setVisible(True)
        self.simops.setChecked(bool(r["simops_involved"]) if "simops_involved" in keys else False)
        self.cert.setChecked(bool(r["certificate_required"]) if "certificate_required" in keys else False)
        try: sims=json.loads(r["simops_json"] or "[]") if "simops_json" in keys else []
        except Exception: sims=[]
        if not sims and self.simops.isChecked():
            sims=[{"department":r["simops_department"],"person":r["simops_person"],"status":r["simops_status"],"date":r["simops_date"],"remarks":r["simops_remarks"]}]
        for s in sims: self.add_simops_row(s)
        if self.simops.isChecked() and not sims: self.add_simops_row()
        try: certs=json.loads(r["certificates_json"] or "[]") if "certificates_json" in keys else []
        except Exception: certs=[]
        if not certs and self.cert.isChecked() and r["certificate_type"]:
            certs=[{"type":r["certificate_type"]}]
        for cdata in certs: self.add_cert_row(cdata)
        if self.cert.isChecked() and not certs: self.add_cert_row()
    def values(self):
        v={}
        for k,w in self.f.items():
            if k=="other_type": continue
            if isinstance(w,QLineEdit): v[k]=w.text().strip()
            elif isinstance(w,QTextEdit): v[k]=w.toPlainText().strip()
            elif isinstance(w,QComboBox): v[k]=w.currentText()
            elif isinstance(w,QDateTimeEdit): v[k]=w.dateTime().toString("yyyy-MM-dd HH:mm")
        if v["permit_type"]=="Other": v["permit_type"]=self.other_type.text().strip() or "Other"
        v["simops_involved"]=1 if self.simops.isChecked() else 0
        v["certificate_required"]=1 if self.cert.isChecked() else 0
        sims=[{k:w.text().strip() for k,w in fields.items()} for _,fields in self.simops_rows] if self.simops.isChecked() else []
        certs=[]
        if self.cert.isChecked():
            for _,fields in self.cert_rows:
                certs.append({"type":fields["type"].currentText(),
                              **{k:fields[k].text().strip() for k in ("number","valid_until","responsible","remarks")}})
        v["simops_json"]=json.dumps(sims); v["certificates_json"]=json.dumps(certs)
        v["simops_department"]=sims[0]["department"] if sims else ""
        v["simops_person"]=sims[0]["person"] if sims else ""
        v["simops_status"]=sims[0]["status"] if sims else ""
        v["simops_date"]=sims[0]["date"] if sims else ""
        v["simops_remarks"]=sims[0]["remarks"] if sims else ""
        v["certificate_type"]=", ".join(c["type"] for c in certs)
        v["jsa_number"]=v.get("ra_jsa_ref",""); v["updated_at"]=datetime.now().strftime("%Y-%m-%d %H:%M")
        return v
    def save(self):
        v=self.values()
        if not v["permit_number"] or not v["work_description"]:
            QMessageBox.warning(self,"Required","Permit No and Work Description are required."); return
        if v["planned_end"]<=v["planned_start"]:
            QMessageBox.warning(self,"Date Error","End/Expiry must be after Start."); return
        c=conn()
        try:
            if self.row:
                cols=list(v); c.execute("UPDATE ptw_permits SET "+",".join(f"{k}=?" for k in cols)+" WHERE id=?",
                                        [v[k] for k in cols]+[self.row["id"]])
            else:
                v["created_at"]=v["updated_at"]; cols=list(v)
                c.execute("INSERT INTO ptw_permits("+",".join(cols)+") VALUES("+",".join("?"*len(cols))+")",
                          [v[k] for k in cols])
            c.commit(); self.accept()
        except Exception as e: QMessageBox.critical(self,"Save Error",str(e))
        finally: c.close()

class PTWSimpleModule(QWidget):
    def __init__(self,parent=None,db=None):
        super().__init__(parent); ensure_columns()
        layout=QVBoxLayout(self)
        layout.addWidget(QLabel("<h2>Permit to Work Tracking Register</h2>"))
        bar=QHBoxLayout(); self.search=QLineEdit(); self.search.setPlaceholderText("Search permit no, type, location, company, holder...")
        self.search.textChanged.connect(self.refresh); bar.addWidget(self.search)
        self.status=QComboBox(); self.status.addItems(["All Statuses"]+STATUSES); self.status.currentTextChanged.connect(self.refresh); bar.addWidget(self.status)
        for label,fn in [("+ Add Permit",self.add),("View / Edit",self.edit),("Daily Revalidation",self.revalidate),("Refresh",self.refresh),("Export Excel",self.export)]:
            b=QPushButton(label); b.clicked.connect(fn); bar.addWidget(b)
        layout.addLayout(bar); self.summary=QLabel(); layout.addWidget(self.summary)
        self.headers=["Permit No","Linked / Previous Permit No","Date Initiated","Type","Work Description","Location","Company","Requester","Performing Authority","Operating Authority","Holder","Issuer","Start","Expiry Date","Days Remaining","Remaining Validity","Status","Revalidation Status","SIMOPS","Certificate"]
        self.table=QTableWidget(); self.table.setColumnCount(len(self.headers)); self.table.setHorizontalHeaderLabels(self.headers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows); self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.doubleClicked.connect(self.edit); layout.addWidget(self.table)
        self.refresh()
    def rows(self):
        c=conn(); rows=c.execute("SELECT * FROM ptw_permits ORDER BY planned_end ASC, id DESC").fetchall(); c.close(); return rows
    def refresh(self):
        q=self.search.text().strip().lower(); st=self.status.currentText(); rows=[]
        for r in self.rows():
            if st!="All Statuses" and r["status"]!=st: continue
            if q and q not in " ".join(str(r[k] or "") for k in r.keys()).lower(): continue
            rows.append(r)
        self.table.setRowCount(len(rows)); counts={s:0 for s in STATUSES}
        for i,r in enumerate(rows):
            if r["status"] in counts: counts[r["status"]]+=1
            rem,pct=validity(r)
            _cc=conn(); _rv=_cc.execute("SELECT work_date,day_status FROM ptw_daily_revalidation WHERE permit_id=? ORDER BY work_date DESC,id DESC LIMIT 1",(r["id"],)).fetchone(); _cc.close()
            reval_status=(f"{_rv['day_status']} ({_rv['work_date']})" if _rv else "Not revalidated")
            vals=[r["permit_number"],(r["original_permit_ref"] if "original_permit_ref" in r.keys() else ""),(r["created_at"] or r["planned_start"]),r["permit_type"],r["work_description"],r["location"],r["performing_company"],
                  r["permit_requester"],r["performing_authority"],r["operating_authority"],r["permit_holder"],r["permit_issuer"],
                  r["planned_start"],r["planned_end"],(str(max((parse_dt(r["planned_end"])-datetime.now()).days,0))+" day(s)" if parse_dt(r["planned_end"]) else ""),rem,r["status"],reval_status,
                  (f'{len(json.loads(r["simops_json"] or "[]"))} concurrence(s)' if r["simops_involved"] else "No"),
                  (r["certificate_type"] or "Yes") if r["certificate_required"] else "No"]
            for j,v in enumerate(vals):
                item=QTableWidgetItem(str(v or "")); item.setData(Qt.UserRole,r["id"]); self.table.setItem(i,j,item)
            colour=None
            if r["status"] in ("Closed","Cancelled"): colour=QColor("#d9d9d9")
            elif pct is not None:
                colour=QColor("#f4cccc" if pct<10 else "#fff2cc" if pct<=30 else "#d9ead3")
            if colour:
                for j in (14,15,16): self.table.item(i,j).setBackground(colour)
        self.table.resizeColumnsToContents()
        self.summary.setText("  |  ".join(f"{k}: {v}" for k,v in counts.items())+f"  |  Showing: {len(rows)}")
    def selected(self):
        row=self.table.currentRow()
        if row<0: return None
        pid=self.table.item(row,0).data(Qt.UserRole); c=conn()
        r=c.execute("SELECT * FROM ptw_permits WHERE id=?",(pid,)).fetchone(); c.close(); return r
    def add(self):
        if PermitDialog(self).exec(): self.refresh()
    def edit(self):
        r=self.selected()
        if r and PermitDialog(self,r).exec(): self.refresh()
    def revalidate(self):
        r=self.selected()
        if not r: QMessageBox.information(self,"Select","Select a permit first."); return
        c=conn(); rows=c.execute("SELECT * FROM ptw_daily_revalidation WHERE permit_id=? ORDER BY work_date DESC,id DESC",(r["id"],)).fetchall(); c.close()
        dlg=QDialog(self); dlg.setWindowTitle("Daily Revalidation - "+str(r["permit_number"])); dlg.resize(760,520)
        lay=QVBoxLayout(dlg); lay.addWidget(QLabel(f"<b>{r['permit_number']}</b> | Status: {r['status']} | Expiry: {r['planned_end']}"))
        tbl=QTableWidget(); tbl.setColumnCount(6)
        tbl.setHorizontalHeaderLabels(["Date","Day Status","Permit Holder","Permit Authority","Recorded By","Comments"])
        tbl.setRowCount(len(rows))
        for i,x in enumerate(rows):
            for j,k in enumerate(["work_date","day_status","permit_holder","permit_authority","recorded_by","comments"]):
                tbl.setItem(i,j,QTableWidgetItem(str(x[k] or "")))
        tbl.resizeColumnsToContents(); lay.addWidget(tbl)
        form=QFormLayout(); fields={}
        for k,label in [("work_date","Date (yyyy-mm-dd)"),("permit_holder","Permit Holder"),("permit_authority","Permit Authority"),("recorded_by","Recorded By"),("comments","Comments")]:
            w=QLineEdit(datetime.now().strftime("%Y-%m-%d") if k=="work_date" else ""); fields[k]=w; form.addRow(label,w)
        status=QComboBox(); status.addItems(["Revalidated","Suspended","Not Revalidated","Closed"]); form.addRow("Day Status",status)
        lay.addLayout(form)
        def save_reval():
            if str(r["status"]).lower()!="active":
                QMessageBox.warning(dlg,"Locked","Daily revalidation only for Active permits."); return
            vals=[r["id"],fields["work_date"].text().strip(),status.currentText(),fields["comments"].text().strip(),
                  fields["recorded_by"].text().strip(),datetime.now().strftime("%Y-%m-%d %H:%M"),
                  fields["permit_holder"].text().strip(),fields["permit_authority"].text().strip()]
            cc=conn(); cc.execute("INSERT INTO ptw_daily_revalidation(permit_id,work_date,day_status,comments,recorded_by,recorded_at,permit_holder,permit_authority) VALUES(?,?,?,?,?,?,?,?)",vals)
            cc.commit(); cc.close(); QMessageBox.information(dlg,"Saved","Daily revalidation saved. Sync to cloud."); dlg.accept()
        btns=QDialogButtonBox(QDialogButtonBox.Save|QDialogButtonBox.Close)
        btns.accepted.connect(save_reval); btns.rejected.connect(dlg.reject); lay.addWidget(btns); dlg.exec()
    def export(self):
        path,_=QFileDialog.getSaveFileName(self,"Export PTW Register","ptw_tracking_register.xlsx","Excel Workbook (*.xlsx)")
        if not path: return
        from openpyxl import Workbook
        wb=Workbook(); ws=wb.active; ws.title="PTW Register"; ws.append(self.headers)
        for i in range(self.table.rowCount()):
            ws.append([self.table.item(i,j).text() for j in range(self.table.columnCount())])
        wb.save(path); QMessageBox.information(self,"Exported",path)
