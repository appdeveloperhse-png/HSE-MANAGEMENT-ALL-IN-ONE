from PySide6.QtWidgets import (
    QGroupBox,
    QVBoxLayout,
    QGridLayout,
    QPushButton,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
)

def add_observation_sync_panel(window, layout, db):
    """Add a manually controlled FastAPI observation and CAPA sync panel."""

    group = QGroupBox("Observation & CAPA Synchronization — Phase 4")
    main_layout = QVBoxLayout(group)

    description = QLabel(
        "Synchronize local HSE observations and CAPA records with the selected "
        "FastAPI cloud site.\n\n"
        "Synchronization includes:\n"
        "• Observations with CAPA Required = Yes or No.\n"
        "• CAPA records linked to observations where applicable.\n"
        "• CAPA evidence attachments in both directions (upload/download).\n"
        "• Direct observation attachments.\n"
        "• Close-out batches and their evidence.\n\n"
        "Existing cloud mappings are reused to prevent duplicate records during "
        "retries. Local records and original attachments are preserved. Cloud "
        "close-outs remain in Draft until submitted and reviewed through the "
        "appropriate workflow."
    )
    description.setWordWrap(True)

    sync_button = QPushButton(
        "Sync Observations & CAPA to FastAPI Cloud"
    )
    sync_button.setMinimumHeight(42)

    conflict_button = QPushButton("Resolve CAPA Conflicts")
    conflict_button.setMinimumHeight(38)

    status = QLabel("Ready. Synchronization has not started.")
    status.setWordWrap(True)

    grid = QGridLayout()
    result_labels = {}

    result_items = [
        ("observations_synced", "Observations synchronized"),
        ("capas_synced", "CAPA records synchronized"),
        ("capa_attachments_uploaded", "CAPA attachments uploaded"),
        ("capa_attachments_downloaded", "CAPA attachments downloaded"),
        ("capa_attachments_synced", "CAPA attachments synchronized (total)"),
        (
            "observation_attachments_synced",
            "Direct observation attachments synchronized",
        ),
        ("closeouts_created", "Close-out batches created"),
        (
            "closeout_evidence_synced",
            "Close-out evidence synchronized",
        ),
    ]

    for row, (key, title) in enumerate(result_items):
        value_label = QLabel("0")
        value_label.setStyleSheet(
            "font-weight: bold; font-size: 15px; padding: 4px;"
        )
        grid.addWidget(QLabel(title), row, 0)
        grid.addWidget(value_label, row, 1)
        result_labels[key] = value_label

    errors_label = QLabel("Errors: 0")

    error_details = QPlainTextEdit()
    error_details.setReadOnly(True)
    error_details.setPlaceholderText(
        "Synchronization errors will appear here."
    )
    error_details.setMaximumHeight(130)

    main_layout.addWidget(description)
    main_layout.addWidget(sync_button)
    main_layout.addWidget(conflict_button)
    main_layout.addWidget(status)
    main_layout.addLayout(grid)
    main_layout.addWidget(errors_label)
    main_layout.addWidget(error_details)

    def run_synchronization():
        client = getattr(window, "_hse_cloud_client", None)
        user = getattr(window, "_hse_cloud_user", None)

        if client is None or user is None:
            QMessageBox.warning(
                window,
                "Cloud Authentication",
                "Connect to FastAPI Cloud before synchronizing.",
            )
            return

        site_id = db.setting("hse_cloud_site_id", "")

        if not site_id:
            QMessageBox.warning(
                window,
                "Cloud Site",
                "Save the selected cloud site before synchronizing.",
            )
            return

        try:
            database_info = db.conn.execute(
                "PRAGMA database_list"
            ).fetchone()

            database_path = (
                database_info["file"]
                if database_info is not None
                else ""
            )

            if not database_path:
                raise RuntimeError(
                    "Unable to determine the active SQLite database path."
                )

        except Exception as exc:
            QMessageBox.critical(
                window,
                "Database Path Error",
                str(exc),
            )
            return

        confirm = QMessageBox.question(
            window,
            "Confirm Cloud Synchronization",
            "Start synchronization of local observations and CAPA records?\n\n"
            "This includes observations marked CAPA Required Yes and No, "
            "CAPA records and their observation links, CAPA evidence attachments, "
            "direct observation attachments, close-out batches and evidence.\n\n"
            "Previously synchronized records will reuse their existing cloud "
            "mappings to avoid duplicate records.\n\n"
            "Local records and original attachments will be preserved. Cloud "
            "close-outs will not be automatically submitted or approved.\n\n"
            "Do you want to continue?",
            QMessageBox.StandardButton.Yes
            | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )

        if confirm != QMessageBox.StandardButton.Yes:
            return

        sync_button.setEnabled(False)
        status.setText("Synchronization in progress...")
        error_details.clear()

        try:
            # Import only when the user starts synchronization. This avoids a
            # circular import while the Cloud Sync panels are being loaded.
            from desktop_agent.cloud_sync_engine import CloudSyncEngine

            engine = CloudSyncEngine(
                client,
                database_path,
                str(site_id),
            )

            results = engine.sync_all()

            if not isinstance(results, dict):
                raise RuntimeError(
                    "The synchronization engine returned an unexpected result."
                )

            for key, _ in result_items:
                result_labels[key].setText(
                    str(results.get(key, 0))
                )

            errors = results.get("errors", [])
            errors_label.setText(f"Errors: {len(errors)}")

            if errors:
                error_details.setPlainText(
                    "\n\n".join(str(error) for error in errors)
                )
                status.setText(
                    "Synchronization finished with errors. "
                    "Review the error details below."
                )
            else:
                status.setText(
                    "Synchronization completed without reported errors."
                )

            summary = (
                f"Observations synchronized: "
                f"{results.get('observations_synced', 0)}\n"
                f"CAPA records synchronized: "
                f"{results.get('capas_synced', 0)}\n"
                f"CAPA attachments uploaded: "
                f"{results.get('capa_attachments_uploaded', 0)}\n"
                f"CAPA attachments downloaded: "
                f"{results.get('capa_attachments_downloaded', 0)}\n"
                f"CAPA attachments synchronized (total): "
                f"{results.get('capa_attachments_synced', 0)}\n"
                f"Direct attachments synchronized: "
                f"{results.get('observation_attachments_synced', 0)}\n"
                f"Close-out batches created: "
                f"{results.get('closeouts_created', 0)}\n"
                f"Close-out evidence synchronized: "
                f"{results.get('closeout_evidence_synced', 0)}\n"
                f"Errors: {len(errors)}"
            )

            if errors:
                QMessageBox.warning(
                    window,
                    "Synchronization Finished",
                    summary,
                )
            else:
                QMessageBox.information(
                    window,
                    "Synchronization Finished",
                    summary,
                )

        except Exception as exc:
            status.setText("Synchronization failed.")
            error_details.setPlainText(str(exc))
            errors_label.setText("Errors: 1")

            QMessageBox.critical(
                window,
                "Synchronization Failed",
                str(exc),
            )

        finally:
            sync_button.setEnabled(True)

    def open_conflict_resolution():
        client = getattr(window, "_hse_cloud_client", None)
        user = getattr(window, "_hse_cloud_user", None)
        if client is None or user is None:
            QMessageBox.warning(
                window,
                "Cloud Authentication",
                "Connect to FastAPI Cloud before resolving "
                "CAPA conflicts.",
            )
            return
        from desktop_agent.capa_edit_ui import (
            show_capa_conflicts_dialog,
        )
        show_capa_conflicts_dialog(window, db, client)

    conflict_button.clicked.connect(open_conflict_resolution)
    sync_button.clicked.connect(run_synchronization)
    layout.addWidget(group)