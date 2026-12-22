"""
HSE CAPA edit + conflict-resolution dialogs.

Safety rules:
- Editing is allowed only for pending CAPAs (not Closed, not Approved).
- Conflict resolution never runs automatically: the user must compare
  desktop vs cloud values and explicitly choose Keep Desktop / Keep Cloud.
- Resolution updates only the conflicted CAPA record and its sync state.
- No CAPA is approved, rejected, submitted or closed by this module.
"""

import hashlib
import json
from datetime import datetime, timezone

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import (
    QComboBox,
    QDateEdit,
    QDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
)


# ----------------------------------------------------------------------
# Pure helpers (also used by tests; no Qt needed)
# ----------------------------------------------------------------------

def payload_hash(payload):
    clean = {
        key: value
        for key, value in (payload or {}).items()
        if key not in ("id", "linked_observation_id")
    }
    encoded = json.dumps(
        clean, sort_keys=True, ensure_ascii=False, default=str,
        separators=(",", ":"),
    ).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


def _row_dict(row):
    return {key: row[key] for key in row.keys()} if row is not None else None


def _mark_synced(conn, local_id, cloud_id, local_payload, cloud_updated_at):
    now = datetime.now(timezone.utc).isoformat()
    cur = conn.execute(
        "UPDATE cloud_capa_sync_state SET local_payload_hash=?, "
        "cloud_updated_at=?, sync_status='synced', conflict_reason='', "
        "last_synced_at=? WHERE local_id=? AND cloud_id=? "
        "AND sync_status='conflict'",
        (payload_hash(local_payload), str(cloud_updated_at or ""), now,
         str(local_id), str(cloud_id)),
    )
    if cur.rowcount != 1:
        conn.rollback()
        raise RuntimeError("Sync state changed before resolution finished.")
    conn.commit()


def resolve_keep_desktop(conn, client, local_id):
    """Desktop wins: send desktop record to cloud, clear conflict state."""
    state = conn.execute(
        "SELECT * FROM cloud_capa_sync_state WHERE local_id=? "
        "AND sync_status='conflict'", (str(local_id),)).fetchone()
    if state is None:
        raise RuntimeError("This CAPA is no longer in conflict state.")
    cloud_id = state["cloud_id"]
    row = conn.execute("SELECT * FROM capa WHERE id=?", (local_id,)).fetchone()
    if row is None:
        raise RuntimeError("Local CAPA record not found.")
    payload = {k: row[k] for k in row.keys() if k != "id"}
    client.update_capa(cloud_id, payload)
    verified = client.get_capa(cloud_id)
    verified_payload = (verified or {}).get("payload") or {}
    if payload_hash(verified_payload) != payload_hash(payload):
        raise RuntimeError(
            "Cloud did not confirm the desktop values. Conflict kept.")
    _mark_synced(conn, local_id, cloud_id, payload,
                 (verified or {}).get("updated_at", ""))
    return cloud_id


def resolve_keep_cloud(conn, client, local_id):
    """Cloud wins: apply cloud payload to desktop, clear conflict state."""
    state = conn.execute(
        "SELECT * FROM cloud_capa_sync_state WHERE local_id=? "
        "AND sync_status='conflict'", (str(local_id),)).fetchone()
    if state is None:
        raise RuntimeError("This CAPA is no longer in conflict state.")
    cloud_id = state["cloud_id"]
    cloud = client.get_capa(cloud_id)
    payload = dict((cloud or {}).get("payload") or {})
    if not payload:
        raise RuntimeError("Cloud CAPA payload is empty. Conflict kept.")
    columns = {r[1] for r in conn.execute("PRAGMA table_info(capa)")}
    fields = [k for k in payload
              if k in columns and k not in ("id", "linked_observation_id")]
    if not fields:
        raise RuntimeError("Cloud payload has no usable CAPA fields.")
    assignments = ", ".join(f"{k}=?" for k in fields)
    cur = conn.execute(
        f"UPDATE capa SET {assignments} WHERE id=?",
        [payload[k] for k in fields] + [local_id],
    )
    if cur.rowcount != 1:
        conn.rollback()
        raise RuntimeError("Local CAPA record not updated. Conflict kept.")
    row = conn.execute("SELECT * FROM capa WHERE id=?", (local_id,)).fetchone()
    local_payload = {k: row[k] for k in row.keys() if k != "id"}
    _mark_synced(conn, local_id, cloud_id, local_payload,
                 (cloud or {}).get("updated_at", ""))
    return cloud_id


# ----------------------------------------------------------------------
# Edit CAPA dialog
# ----------------------------------------------------------------------

def show_edit_capa_dialog(parent, db, capa_id, on_saved=None,
                          open_linked_observation=None):
    row = db.fetchone("SELECT * FROM capa WHERE id=?", (capa_id,))
    if row is None:
        QMessageBox.warning(parent, "CAPA", "CAPA record not found.")
        return
    capa = _row_dict(row)

    obs = None
    if capa.get("linked_observation_id"):
        obs = db.fetchone("SELECT * FROM observations WHERE id=?",
                          (capa["linked_observation_id"],))
    if obs is None and str(capa.get("reference_number") or "").strip():
        obs = db.fetchone("SELECT * FROM observations WHERE number=?",
                          (str(capa["reference_number"]).strip(),))
    obs = _row_dict(obs)

    locked = (
        str(capa.get("status") or "").strip().casefold() == "closed"
        or str(capa.get("approval_status") or "").strip().casefold()
        == "approved"
        or str(capa.get("capa_closeout_status") or "").strip().casefold()
        == "approved"
    )

    dialog = QDialog(parent)
    dialog.setWindowTitle(f"Edit CAPA — {capa.get('number') or capa_id}")
    dialog.resize(760, 720)
    layout = QVBoxLayout(dialog)

    # Linked observation summary (read-only here; full edit via button)
    obs_box = QGroupBox("Linked HSE Inspection Observation")
    obs_form = QFormLayout(obs_box)
    if obs:
        obs_form.addRow("Observation No.:",
                        QLabel(str(obs.get("number") or "")))
        obs_form.addRow("Status:", QLabel(str(obs.get("status") or "")))
        finding = QTextEdit(str(obs.get("finding")
                                or obs.get("observation")
                                or obs.get("description") or ""))
        finding.setReadOnly(True)
        finding.setMaximumHeight(80)
        obs_form.addRow("Observation:", finding)
    else:
        obs_form.addRow(QLabel(
            "This CAPA is not linked to an HSE inspection observation."))
    layout.addWidget(obs_box)

    if obs and open_linked_observation is not None:
        open_btn = QPushButton("Open / Edit Linked Observation")
        open_btn.clicked.connect(
            lambda: (dialog.accept(), open_linked_observation()))
        layout.addWidget(open_btn)

    # Editable CAPA fields
    capa_box = QGroupBox(
        "CAPA Details" + ("  (locked: Closed/Approved)" if locked else ""))
    form = QFormLayout(capa_box)
    form.addRow("CAPA No.:", QLabel(str(capa.get("number") or "")))
    form.addRow("Status:", QLabel(
        f"{capa.get('status') or ''} / "
        f"{capa.get('approval_status') or ''}"))

    responsible = QLineEdit(str(capa.get("responsible") or ""))
    form.addRow("Responsible:", responsible)

    priority = QComboBox()
    priority.addItems(["Low", "Medium", "High", "Critical"])
    current_priority = str(capa.get("priority") or "Medium")
    if current_priority not in ["Low", "Medium", "High", "Critical"]:
        priority.addItem(current_priority)
    priority.setCurrentText(current_priority)
    form.addRow("Priority:", priority)

    target = QDateEdit()
    target.setCalendarPopup(True)
    target.setDisplayFormat("yyyy-MM-dd")
    parsed = QDate.fromString(str(capa.get("target_date") or "")[:10],
                              "yyyy-MM-dd")
    target.setDate(parsed if parsed.isValid() else QDate.currentDate())
    form.addRow("Target Date:", target)

    root_cause = QTextEdit(str(capa.get("root_cause") or ""))
    root_cause.setMaximumHeight(70)
    form.addRow("Root Cause:", root_cause)

    corrective = QTextEdit(str(capa.get("corrective_action") or ""))
    corrective.setMaximumHeight(90)
    form.addRow("Corrective Action:", corrective)

    preventive = QTextEdit(str(capa.get("preventive_action") or ""))
    preventive.setMaximumHeight(70)
    form.addRow("Preventive Action:", preventive)
    layout.addWidget(capa_box)

    note = QLabel(
        "Saved changes stay on this desktop until the next cloud sync, "
        "which will upload them." if not locked else
        "Closed/Approved CAPAs cannot be edited here.")
    note.setWordWrap(True)
    layout.addWidget(note)

    buttons = QHBoxLayout()
    save_btn = QPushButton("Save CAPA")
    cancel_btn = QPushButton("Cancel")
    buttons.addStretch(1)
    buttons.addWidget(save_btn)
    buttons.addWidget(cancel_btn)
    layout.addLayout(buttons)

    for widget in (responsible, priority, target, root_cause,
                   corrective, preventive, save_btn):
        widget.setEnabled(not locked)

    def save():
        if not responsible.text().strip():
            QMessageBox.warning(dialog, "CAPA",
                                "Responsible cannot be empty.")
            return
        db.conn.execute(
            "UPDATE capa SET responsible=?, priority=?, target_date=?, "
            "root_cause=?, corrective_action=?, preventive_action=? "
            "WHERE id=?",
            (responsible.text().strip(), priority.currentText(),
             target.date().toString("yyyy-MM-dd"),
             root_cause.toPlainText().strip(),
             corrective.toPlainText().strip(),
             preventive.toPlainText().strip(), capa_id),
        )
        db.conn.commit()
        QMessageBox.information(dialog, "CAPA", "CAPA changes saved.")
        dialog.accept()
        if on_saved is not None:
            on_saved()

    save_btn.clicked.connect(save)
    cancel_btn.clicked.connect(dialog.reject)
    dialog.exec()


# ----------------------------------------------------------------------
# Conflict resolution dialog
# ----------------------------------------------------------------------

_COMPARE_FIELDS = [
    "number", "reference_number", "finding", "observation_text",
    "root_cause", "corrective_action", "preventive_action",
    "responsible", "priority", "target_date", "status",
    "approval_status", "completion_pct", "action_status",
]


def show_capa_conflicts_dialog(parent, db, client):
    if client is None:
        QMessageBox.warning(
            parent, "CAPA Conflicts",
            "Connect to FastAPI Cloud first, then open this screen.")
        return
    try:
        states = db.conn.execute(
            "SELECT * FROM cloud_capa_sync_state "
            "WHERE sync_status='conflict' ORDER BY local_id").fetchall()
    except Exception:
        states = []
    if not states:
        QMessageBox.information(parent, "CAPA Conflicts",
                                "No CAPA conflicts. All clear.")
        return

    dialog = QDialog(parent)
    dialog.setWindowTitle("Resolve CAPA Conflicts")
    dialog.resize(900, 640)
    layout = QVBoxLayout(dialog)
    layout.addWidget(QLabel(
        "These CAPAs changed on both desktop and cloud. Nothing was "
        "overwritten. Compare the values, then choose which side wins."))

    conflict_list = QListWidget()
    for state in states:
        local = db.fetchone("SELECT number FROM capa WHERE id=?",
                            (state["local_id"],))
        number = local["number"] if local else "?"
        conflict_list.addItem(
            f"CAPA {number}  (local ID {state['local_id']})")
    layout.addWidget(conflict_list)

    table = QTableWidget(0, 3)
    table.setHorizontalHeaderLabels(["Field", "Desktop", "Cloud"])
    table.horizontalHeader().setStretchLastSection(True)
    layout.addWidget(table)

    status = QLabel("Select a conflict above to compare values.")
    status.setWordWrap(True)
    layout.addWidget(status)

    buttons = QHBoxLayout()
    keep_desktop_btn = QPushButton("Keep Desktop")
    keep_cloud_btn = QPushButton("Keep Cloud")
    close_btn = QPushButton("Close")
    buttons.addWidget(keep_desktop_btn)
    buttons.addWidget(keep_cloud_btn)
    buttons.addStretch(1)
    buttons.addWidget(close_btn)
    layout.addLayout(buttons)

    current = {"local_id": None}

    def load_selected():
        index = conflict_list.currentRow()
        if index < 0:
            return
        state = states[index]
        local_id = state["local_id"]
        current["local_id"] = local_id
        local_row = db.fetchone("SELECT * FROM capa WHERE id=?",
                                (local_id,))
        local = _row_dict(local_row) or {}
        try:
            cloud = client.get_capa(state["cloud_id"]) or {}
            cloud_payload = cloud.get("payload") or {}
        except Exception as exc:
            status.setText(f"Could not load cloud CAPA: {exc}")
            return
        rows = []
        for field in _COMPARE_FIELDS:
            desktop_value = "" if local.get(field) is None \
                else str(local.get(field))
            cloud_value = "" if cloud_payload.get(field) is None \
                else str(cloud_payload.get(field))
            if desktop_value != cloud_value:
                rows.append((field, desktop_value, cloud_value))
        table.setRowCount(len(rows) or 1)
        if rows:
            for r, (field, desktop_value, cloud_value) in enumerate(rows):
                table.setItem(r, 0, QTableWidgetItem(field))
                table.setItem(r, 1, QTableWidgetItem(desktop_value))
                table.setItem(r, 2, QTableWidgetItem(cloud_value))
            status.setText(f"{len(rows)} field(s) differ. Choose "
                           "Keep Desktop or Keep Cloud.")
        else:
            table.setItem(0, 0, QTableWidgetItem(
                "No visible field differences"))
            table.setItem(0, 1, QTableWidgetItem(""))
            table.setItem(0, 2, QTableWidgetItem(""))
            status.setText("Values look the same; either choice is safe.")

    def resolve(keep_desktop):
        local_id = current["local_id"]
        if local_id is None:
            QMessageBox.warning(dialog, "CAPA Conflicts",
                                "Select a conflict first.")
            return
        side = "Desktop" if keep_desktop else "Cloud"
        confirm = QMessageBox.question(
            dialog, "Confirm Resolution",
            f"Keep {side} values for this CAPA?\n\nThe other side will "
            "be updated to match. This cannot be undone automatically.",
            QMessageBox.StandardButton.Yes
            | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if confirm != QMessageBox.StandardButton.Yes:
            return
        try:
            if keep_desktop:
                resolve_keep_desktop(db.conn, client, local_id)
            else:
                resolve_keep_cloud(db.conn, client, local_id)
        except Exception as exc:
            QMessageBox.critical(dialog, "Resolution Failed", str(exc))
            return
        QMessageBox.information(
            dialog, "Conflict Resolved",
            f"Kept {side} values. Run synchronization once; it should "
            "report all zero, errors 0.")
        dialog.accept()

    conflict_list.currentRowChanged.connect(lambda _i: load_selected())
    keep_desktop_btn.clicked.connect(lambda: resolve(True))
    keep_cloud_btn.clicked.connect(lambda: resolve(False))
    close_btn.clicked.connect(dialog.reject)
    if states:
        conflict_list.setCurrentRow(0)
    dialog.exec()
