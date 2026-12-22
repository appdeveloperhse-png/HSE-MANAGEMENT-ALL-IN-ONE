import json
import sqlite3

from PySide6.QtWidgets import (
    QGroupBox,
    QFormLayout,
    QLineEdit,
    QPushButton,
    QLabel,
    QComboBox,
    QMessageBox,
    QHBoxLayout,
)

from desktop_agent.cloud_client import HSECloudClient
from desktop_agent.cloud_sync_manual_ui import add_observation_sync_panel
from desktop_agent.capa_cloud_sync import CAPACloudSynchronizer


def add_fastapi_cloud_panel(window, layout, db):
    """Add FastAPI connection, device registration and sync panels."""

    group = QGroupBox("HSE Cloud API - FastAPI Connection")
    form = QFormLayout(group)

    # ---------------------------------------------------------
    # Connection fields
    # ---------------------------------------------------------

    api_url = QLineEdit(
        db.setting("hse_cloud_api_url", "http://127.0.0.1:8000")
    )
    api_url.setPlaceholderText("https://your-cloud-server.com")

    email = QLineEdit(db.setting("hse_cloud_email", ""))
    email.setPlaceholderText("HSE Cloud account email")

    password = QLineEdit()
    password.setEchoMode(QLineEdit.EchoMode.Password)
    password.setPlaceholderText("HSE Cloud account password")

    site_combo = QComboBox()
    site_combo.addItem("Log in to load available sites", None)

    status = QLabel("Not connected to HSE Cloud.")
    status.setWordWrap(True)
    status.setStyleSheet("color: #526477; padding: 5px;")

    login_button = QPushButton("Connect & Load Company Sites")
    login_button.setMinimumHeight(38)

    save_site_button = QPushButton("Save Selected Cloud Site")
    save_site_button.setMinimumHeight(36)
    save_site_button.setEnabled(False)

    read_capa_button = QPushButton(
        "Compare Local / Cloud CAPA 49 (Read Only)"
    )
    read_capa_button.setMinimumHeight(36)
    read_capa_button.setEnabled(False)

    capa_sync_button = QPushButton(
        "Synchronize CAPA Records Only"
    )
    capa_sync_button.setMinimumHeight(38)
    capa_sync_button.setEnabled(False)
    capa_sync_button.setToolTip(
        "Synchronizes CAPA records only. "
        "Does not synchronize observations or close-out records."
    )

    form.addRow("Cloud API URL", api_url)
    form.addRow("Account Email", email)
    form.addRow("Password", password)
    form.addRow("Company Site", site_combo)
    form.addRow(login_button)
    form.addRow(save_site_button)
    form.addRow(read_capa_button)
    form.addRow(capa_sync_button)
    form.addRow("Connection Status", status)

    # ---------------------------------------------------------
    # Device Registration section
    # ---------------------------------------------------------

    device_group = QGroupBox("Device Registration (Phase 4)")
    device_form = QFormLayout(device_group)

    device_name_edit = QLineEdit(
        db.setting("hse_cloud_device_name", "HSE Desktop 01")
    )
    device_name_edit.setPlaceholderText("Name for this computer")

    device_status = QLabel(_get_device_status_text(db))
    device_status.setWordWrap(True)
    device_status.setStyleSheet("color: #526477; padding: 5px;")

    register_button = QPushButton("Register This Computer")
    register_button.setMinimumHeight(36)

    authenticate_button = QPushButton("Authenticate / Check Device")
    authenticate_button.setMinimumHeight(36)

    button_row = QHBoxLayout()
    button_row.addWidget(register_button)
    button_row.addWidget(authenticate_button)

    device_form.addRow("Device Name", device_name_edit)
    device_form.addRow(button_row)
    device_form.addRow("Device Status", device_status)

    # ---------------------------------------------------------
    # Helper functions
    # ---------------------------------------------------------

    def _require_connected_client():
        client = getattr(window, "_hse_cloud_client", None)

        if client is None or not getattr(client, "access_token", None):
            raise RuntimeError(
                "Please connect with your HSE Cloud account first "
                "(Connect & Load Company Sites)."
            )

        return client

    # ---------------------------------------------------------
    # FastAPI Login and Company Site Loading
    # ---------------------------------------------------------

    def connect_cloud():
        url = api_url.text().strip()
        user_email = email.text().strip()
        user_password = password.text()

        if not url or not user_email or not user_password:
            QMessageBox.warning(
                window,
                "Cloud Connection",
                "Enter the Cloud API URL, email and password.",
            )
            return

        login_button.setEnabled(False)
        save_site_button.setEnabled(False)
        read_capa_button.setEnabled(False)
        capa_sync_button.setEnabled(False)
        status.setText("Connecting to HSE Cloud...")

        try:
            client = HSECloudClient(url)
            client.login(user_email, user_password)
            user = client.get_current_user()

            company_id = user.get("company_id")

            if not company_id:
                raise RuntimeError(
                    "Your account is not linked to a company."
                )

            # Load company sites
            sites = client._request(
                "GET",
                f"/api/v1/companies/{company_id}/sites",
                headers=client._authorization_headers(),
            )

            if isinstance(sites, dict):
                sites = sites.get("items", sites.get("sites", []))

            site_combo.clear()

            if not sites:
                site_combo.addItem("No sites available", None)
            else:
                for site in sites:
                    site_combo.addItem(
                        site.get("name", "Unnamed site"),
                        site.get("id"),
                    )

            # Restore previously selected site
            saved_site_id = db.setting("hse_cloud_site_id", "")

            if saved_site_id:
                for i in range(site_combo.count()):
                    if str(site_combo.itemData(i)) == str(saved_site_id):
                        site_combo.setCurrentIndex(i)
                        break

            # Save connection settings
            db.set_setting("hse_cloud_api_url", url)
            db.set_setting("hse_cloud_email", user_email)
            db.set_setting("hse_cloud_company_id", str(company_id))

            # Keep authenticated client available to other panels
            window._hse_cloud_client = client
            window._hse_cloud_user = user

            has_valid_site = site_combo.currentData() is not None
            save_site_button.setEnabled(has_valid_site)
            read_capa_button.setEnabled(has_valid_site)

            saved_site_matches = (
                has_valid_site
                and str(site_combo.currentData()) == str(saved_site_id)
                and bool(saved_site_id)
            )
            capa_sync_button.setEnabled(saved_site_matches)

            status.setText(
                "Connected successfully.\n"
                f"Account: {user.get('email', user_email)}\n"
                f"Company ID: {company_id}\n"
                f"Available sites: {site_combo.count()}"
            )

            password.clear()
            device_status.setText(_get_device_status_text(db))

            QMessageBox.information(
                window,
                "HSE Cloud Connected",
                "Login successful. Company sites have been loaded.",
            )

        except Exception as exc:
            window._hse_cloud_client = None
            window._hse_cloud_user = None
            read_capa_button.setEnabled(False)
            capa_sync_button.setEnabled(False)
            save_site_button.setEnabled(False)
            status.setText(f"Connection failed: {exc}")

            QMessageBox.critical(
                window,
                "HSE Cloud Connection Failed",
                str(exc),
            )

        finally:
            login_button.setEnabled(True)

    # ---------------------------------------------------------
    # Read-only CAPA cloud verification (no local/cloud writes)
    # ---------------------------------------------------------

    def read_mapped_capa_cloud_only():
        """Compare local CAPA 49 with its cloud record using read-only queries."""

        try:
            client = _require_connected_client()

            # Read the existing mapping from SQLite; do not create or update it.
            mapping = db.conn.execute(
                """SELECT cloud_id FROM cloud_sync_mapping
                   WHERE local_table = 'capa' AND local_id = '49'
                     AND sync_status = 'synced'
                   LIMIT 1"""
            ).fetchone()

            if not mapping or not mapping[0]:
                raise RuntimeError(
                    "No existing synced cloud mapping was found for local CAPA 49."
                )

            cloud_id = str(mapping[0])
            local_row = db.conn.execute(
                "SELECT * FROM capa WHERE id = 49 LIMIT 1"
            ).fetchone()

            if not local_row:
                raise RuntimeError("Local CAPA 49 was not found.")

            # SELECT and GET only: this comparison makes no database changes.
            local_record = dict(local_row)
            cloud_record = client.get_capa(cloud_id)

            if not isinstance(cloud_record, dict):
                raise RuntimeError(
                    "Cloud returned an unexpected CAPA response."
                )

            cloud_payload = cloud_record.get("payload") or {}

            if not isinstance(cloud_payload, dict):
                raise RuntimeError(
                    "Cloud CAPA payload is not a valid object."
                )

            def _display(value):
                if value is None:
                    return "<NULL>"
                return str(value)

            comparisons = []
            differences = []

            for field, cloud_value in cloud_payload.items():
                if field not in local_record:
                    comparisons.append(
                        f"{field}: NOT PRESENT LOCALLY | "
                        f"CLOUD={_display(cloud_value)}"
                    )
                    continue

                local_value = local_record[field]

                # Compare values as strings while preserving NULL vs empty text.
                is_match = (
                    local_value is None and cloud_value is None
                ) or (
                    local_value is not None
                    and cloud_value is not None
                    and str(local_value) == str(cloud_value)
                )

                marker = "MATCH" if is_match else "DIFFERENT"

                line = (
                    f"{field}: {marker}\n"
                    f"    LOCAL: {_display(local_value)}\n"
                    f"    CLOUD: {_display(cloud_value)}"
                )

                comparisons.append(line)

                if not is_match:
                    differences.append(field)

            local_only_fields = [
                field for field in local_record
                if field not in cloud_payload
            ]

            summary = (
                f"Local CAPA ID: {local_record.get('id')}\n"
                f"CAPA Number: {local_record.get('number')}\n"
                f"Existing Cloud UUID: {cloud_id}\n"
                f"Cloud CAPA Number: {cloud_record.get('capa_number')}\n"
                f"Cloud Updated At: {cloud_record.get('updated_at')}\n\n"
                f"Compared cloud payload fields: {len(cloud_payload)}\n"
                f"Different fields: {len(differences)}\n"
                f"Different field names: "
                f"{', '.join(differences) if differences else 'None'}\n\n"
                "FIELD-BY-FIELD COMPARISON (READ-ONLY):\n"
                + "\n\n".join(comparisons)
                + "\n\nLOCAL-ONLY DATABASE FIELDS "
                "(not included in cloud payload):\n"
                + "\n".join(
                    f"{field}: {_display(local_record[field])}"
                    for field in local_only_fields
                )
                + "\n\nNo local or cloud records were changed."
            )

            message = QMessageBox(window)
            message.setWindowTitle(
                "CAPA 49 — Local / Cloud Read-Only Comparison"
            )
            message.setIcon(QMessageBox.Icon.Information)
            message.setText(
                "Read-only comparison completed. "
                f"{len(differences)} of {len(cloud_payload)} "
                "payload fields differ. No records were changed."
            )
            message.setDetailedText(summary)
            message.setStandardButtons(QMessageBox.StandardButton.Ok)
            message.exec()

        except Exception as exc:
            QMessageBox.critical(
                window,
                "CAPA Read-Only Comparison Failed",
                str(exc),
            )

    # ---------------------------------------------------------
    # CAPA RECORDS ONLY SYNCHRONIZATION
    # ---------------------------------------------------------

    def synchronize_capa_records_only():
        """
        Run bidirectional CAPA record synchronization only.

        This deliberately does not call CloudSyncEngine.sync_all().
        Therefore, it does not synchronize observations, observation
        attachments, close-out batches or close-out evidence.

        CAPA attachments are also excluded from this records-only action.

        A dedicated SQLite connection is used so synchronizer commits
        cannot commit unrelated pending work on the application's
        long-lived Database connection.
        """

        connection = None

        try:
            client = _require_connected_client()

            site_id = db.setting("hse_cloud_site_id", "")

            if not site_id:
                raise RuntimeError(
                    "Please select and save a Company Site first."
                )

            reply = QMessageBox.question(
                window,
                "Confirm CAPA Records Synchronization",
                "You are about to synchronize CAPA RECORDS ONLY "
                "between this desktop and HSE Cloud.\n\n"
                "This operation may upload local CAPAs, download "
                "cloud-only CAPAs and update mapped CAPA records.\n\n"
                "It will NOT synchronize:\n"
                "• Observations\n"
                "• Observation attachments\n"
                "• Close-out batches or evidence\n"
                "• CAPA attachments\n\n"
                "Conflicting CAPA changes will be reported by the "
                "synchronizer and will not be automatically resolved.\n\n"
                "Do you want to continue?",
                QMessageBox.StandardButton.Yes
                | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )

            if reply != QMessageBox.StandardButton.Yes:
                return

            capa_sync_button.setEnabled(False)
            read_capa_button.setEnabled(False)
            status.setText("Synchronizing CAPA records only...")

            # Resolve the active database file from the application's
            # existing connection, then open an isolated connection.
            # CAPACloudSynchronizer commits its own operations; passing
            # db.conn directly could commit unrelated application work.
            if getattr(db, "conn", None) is None:
                raise RuntimeError(
                    "The local HSE database connection is unavailable."
                )

            if db.conn.in_transaction:
                raise RuntimeError(
                    "The local HSE database has an active transaction. "
                    "Please finish or save the current operation before "
                    "starting CAPA synchronization."
                )

            database_rows = db.conn.execute(
                "PRAGMA database_list"
            ).fetchall()

            database_path = next(
                (
                    row["file"]
                    for row in database_rows
                    if row["name"] == "main"
                ),
                "",
            )

            if not database_path:
                raise RuntimeError(
                    "The active HSE database file path could not be resolved."
                )

            connection = sqlite3.connect(database_path)
            connection.row_factory = sqlite3.Row
            connection.execute("PRAGMA foreign_keys = ON")

            sync_results = {
                "capas_synced": 0,
                "capas_uploaded": 0,
                "capas_downloaded": 0,
                "capas_updated_from_cloud": 0,
                "capa_conflicts": 0,
                "errors": [],
            }

            def record_capa_error(item, error):
                sync_results["errors"].append({
                    "item": str(item),
                    "error": str(error),
                })

            synchronizer = CAPACloudSynchronizer(
                client,
                connection,
                str(site_id),
                sync_results,
                record_capa_error,
            )

            returned_results = synchronizer.sync()

            if isinstance(returned_results, dict):
                sync_results.update(returned_results)

            uploaded = int(
                sync_results.get("capas_uploaded", 0) or 0
            )
            downloaded = int(
                sync_results.get("capas_downloaded", 0) or 0
            )
            updated = int(
                sync_results.get("capas_updated_from_cloud", 0) or 0
            )
            conflicts = int(
                sync_results.get("capa_conflicts", 0) or 0
            )

            total_synced = uploaded + downloaded + updated

            errors = sync_results.get("errors", [])
            if not isinstance(errors, list):
                errors = []

            status_text = (
                "CAPA records-only synchronization finished.\n"
                f"Uploaded: {uploaded} | "
                f"Downloaded: {downloaded} | "
                f"Updated from cloud: {updated} | "
                f"Conflicts: {conflicts} | "
                f"Errors: {len(errors)}"
            )
            status.setText(status_text)

            details = (
                "CAPA RECORDS-ONLY SYNCHRONIZATION RESULT\n\n"
                f"CAPA records synchronized: {total_synced}\n"
                f"Uploaded to cloud: {uploaded}\n"
                f"Downloaded from cloud: {downloaded}\n"
                f"Updated from cloud: {updated}\n"
                f"Conflicts reported: {conflicts}\n"
                f"Errors: {len(errors)}\n\n"
                "CAPA attachments were not included.\n"
                "Observations and close-out records were not included.\n"
            )

            if errors:
                details += "\nERROR DETAILS:\n"

                for item in errors:
                    if isinstance(item, dict):
                        details += (
                            f"\n{item.get('item', 'CAPA')}: "
                            f"{item.get('error', 'Unknown error')}"
                        )
                    else:
                        details += f"\n{item}"

            message = QMessageBox(window)
            message.setWindowTitle(
                "CAPA Records-Only Synchronization"
            )

            if errors or conflicts:
                message.setIcon(QMessageBox.Icon.Warning)
            else:
                message.setIcon(QMessageBox.Icon.Information)

            message.setText(
                "CAPA records-only synchronization completed.\n\n"
                f"Uploaded: {uploaded}\n"
                f"Downloaded: {downloaded}\n"
                f"Updated: {updated}\n"
                f"Conflicts: {conflicts}\n"
                f"Errors: {len(errors)}"
            )
            message.setDetailedText(details)
            message.setStandardButtons(QMessageBox.StandardButton.Ok)
            message.exec()

        except Exception as exc:
            status.setText(
                f"CAPA-only synchronization failed: {exc}"
            )

            QMessageBox.critical(
                window,
                "CAPA Records Synchronization Failed",
                str(exc),
            )

        finally:
            if connection is not None:
                try:
                    connection.close()
                except Exception:
                    pass

            capa_sync_button.setEnabled(
                bool(
                    getattr(window, "_hse_cloud_client", None)
                    and getattr(
                        getattr(window, "_hse_cloud_client", None),
                        "access_token",
                        None,
                    )
                    and db.setting("hse_cloud_site_id", "")
                )
            )
            read_capa_button.setEnabled(
                bool(
                    getattr(window, "_hse_cloud_client", None)
                    and getattr(
                        getattr(window, "_hse_cloud_client", None),
                        "access_token",
                        None,
                    )
                )
            )

    # ---------------------------------------------------------
    # Save selected cloud site
    # ---------------------------------------------------------

    def save_selected_site():
        site_id = site_combo.currentData()

        if not site_id:
            QMessageBox.warning(
                window,
                "Cloud Site",
                "Select a valid company site first.",
            )
            return

        try:
            db.set_setting("hse_cloud_site_id", str(site_id))
            db.set_setting(
                "hse_cloud_site_name",
                site_combo.currentText(),
            )

            status.setText(
                "Connected. Selected cloud site: "
                f"{site_combo.currentText()}"
            )

            capa_sync_button.setEnabled(
                bool(
                    getattr(window, "_hse_cloud_client", None)
                    and getattr(
                        getattr(window, "_hse_cloud_client", None),
                        "access_token",
                        None,
                    )
                )
            )

            read_capa_button.setEnabled(
                bool(
                    getattr(window, "_hse_cloud_client", None)
                    and getattr(
                        getattr(window, "_hse_cloud_client", None),
                        "access_token",
                        None,
                    )
                )
            )

            QMessageBox.information(
                window,
                "Cloud Site Saved",
                "The selected cloud site has been saved on this computer.",
            )

        except Exception as exc:
            QMessageBox.critical(
                window,
                "Cloud Site Save Failed",
                str(exc),
            )

    # ---------------------------------------------------------
    # Device Registration
    # ---------------------------------------------------------

    def register_this_device():
        try:
            client = _require_connected_client()

            site_id = db.setting("hse_cloud_site_id", "")

            if not site_id:
                raise RuntimeError(
                    "Please select and save a Company Site first."
                )

            device_name = device_name_edit.text().strip()

            if not device_name:
                raise RuntimeError("Please enter a Device Name.")

            # Prevent accidental re-registration
            existing_uid = db.setting("hse_cloud_device_uid", "")

            if existing_uid:
                reply = QMessageBox.question(
                    window,
                    "Device Already Registered",
                    "This computer already has a saved device identity.\n\n"
                    "Do you really want to register a NEW device?\n"
                    "(Only do this if the previous registration was "
                    "deleted or revoked on the server.)",
                    QMessageBox.StandardButton.Yes
                    | QMessageBox.StandardButton.No,
                )

                if reply != QMessageBox.StandardButton.Yes:
                    return

            register_button.setEnabled(False)
            authenticate_button.setEnabled(False)

            device_status.setText("Registering this computer...")

            result = client.register_device(
                site_id=site_id,
                device_name=device_name,
            )

            device_uid = result.get("device_uid")
            device_id = result.get("id")
            returned_name = result.get("device_name", device_name)

            if not device_uid:
                raise RuntimeError(
                    "Registration succeeded but no device_uid was returned."
                )

            # Persist device identity
            db.set_setting("hse_cloud_device_uid", str(device_uid))
            db.set_setting(
                "hse_cloud_device_id",
                str(device_id) if device_id else "",
            )
            db.set_setting(
                "hse_cloud_device_name",
                str(returned_name),
            )

            device_status.setText(_get_device_status_text(db))

            QMessageBox.information(
                window,
                "Device Registered",
                "This computer has been registered successfully.\n\n"
                f"Device Name: {returned_name}\n"
                f"Device UID: {device_uid}\n\n"
                "The device credential is stored securely in Windows "
                "Credential Manager.",
            )

        except Exception as exc:
            device_status.setText(f"Registration failed: {exc}")

            QMessageBox.critical(
                window,
                "Device Registration Failed",
                str(exc),
            )

        finally:
            register_button.setEnabled(True)
            authenticate_button.setEnabled(True)

    # ---------------------------------------------------------
    # Device Authentication
    # ---------------------------------------------------------

    def authenticate_this_device():
        try:
            client = _require_connected_client()

            device_uid = db.setting("hse_cloud_device_uid", "")

            if not device_uid:
                raise RuntimeError(
                    "No device is registered on this computer yet.\n"
                    "Please click 'Register This Computer' first."
                )

            authenticate_button.setEnabled(False)
            register_button.setEnabled(False)

            device_status.setText("Authenticating device...")

            result = client.authenticate_device(device_uid)

            message = result.get(
                "message",
                "Device authenticated.",
            )
            last_seen = result.get("last_seen_at", "")

            device_status.setText(
                _get_device_status_text(db)
                + f"\nLast authenticated: {last_seen}"
            )

            QMessageBox.information(
                window,
                "Device Authenticated",
                f"{message}\n\nDevice UID: {device_uid}",
            )

        except Exception as exc:
            device_status.setText(f"Authentication failed: {exc}")

            QMessageBox.critical(
                window,
                "Device Authentication Failed",
                str(exc),
            )

        finally:
            authenticate_button.setEnabled(True)
            register_button.setEnabled(True)

    # ---------------------------------------------------------
    # Connect button signals
    # ---------------------------------------------------------

    login_button.clicked.connect(connect_cloud)
    read_capa_button.clicked.connect(read_mapped_capa_cloud_only)
    capa_sync_button.clicked.connect(synchronize_capa_records_only)
    save_site_button.clicked.connect(save_selected_site)
    register_button.clicked.connect(register_this_device)
    authenticate_button.clicked.connect(authenticate_this_device)

    # ---------------------------------------------------------
    # Add existing connection and device panels
    # ---------------------------------------------------------

    layout.addWidget(group)
    layout.addWidget(device_group)

    # ---------------------------------------------------------
    # Add manual observation synchronization panel (Phase 5)
    # ---------------------------------------------------------

    add_observation_sync_panel(window, layout, db)


def _get_device_status_text(db):
    """Return a short human-readable device status from local settings."""

    device_uid = db.setting("hse_cloud_device_uid", "")
    device_name = db.setting("hse_cloud_device_name", "")
    device_id = db.setting("hse_cloud_device_id", "")

    if not device_uid:
        return "Not registered on this computer yet."

    lines = [
        "Registered on this computer.",
        f"Device Name: {device_name or '(not set)'}",
        f"Device UID: {device_uid}",
    ]

    if device_id:
        lines.append(f"Cloud Device ID: {device_id}")

    return "\n".join(lines)