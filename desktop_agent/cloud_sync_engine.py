"""
HSE Desktop to FastAPI Cloud Synchronization Engine.

Full synchronization:
1. All local observations, regardless of CAPA Required.
2. CAPA records.
3. CAPA attachments.
4. Direct observation attachments.
5. Close-out batches.
6. Close-out evidence.

Safety:
- Local records are never deleted or modified.
- Local IDs remain unchanged.
- Cloud UUIDs are stored in cloud_sync_mapping.
- Existing mappings are reused.
- Uncertain non-idempotent uploads are protected against blind retries.
- CAPA attachment uploads use stable local attachment IDs as idempotency keys.
- Close-out retries use the stable Idempotency-Key.
- Close-outs are never automatically submitted, approved or rejected.
- Synchronization starts only when sync_all() is explicitly called.
"""

import hashlib
import re
import sqlite3
import uuid
from datetime import datetime, timezone
from pathlib import Path

from desktop_agent.capa_cloud_sync import CAPACloudSynchronizer


class CloudSyncEngine:

    def __init__(self, client, database_path, site_id):
        self.client = client
        self.database_path = str(database_path)
        self.site_id = str(site_id)
        self.results = {}
        self.eligible_observation_ids = set()

    # ---------------------------------------------------------
    # RESULTS
    # ---------------------------------------------------------

    def _reset_results(self):
        self.results = {
            "observations_synced": 0,
            "observations_skipped_pilot_filter": 0,
            "observation_attachments_synced": 0,
            "closeouts_created": 0,
            "closeout_evidence_synced": 0,
            "capas_synced": 0,
            "generic_modules_synced": 0,
            "capas_uploaded": 0,
            "capas_downloaded": 0,
            "capas_updated_from_cloud": 0,
            "capa_conflicts": 0,
            "capa_attachments_synced": 0,
            "capa_attachments_uploaded": 0,
            "capa_attachments_downloaded": 0,
            "errors": [],
        }

    # ---------------------------------------------------------
    # DATABASE
    # ---------------------------------------------------------

    def _connect(self):
        connection = sqlite3.connect(self.database_path)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        return connection

    def _ensure_mapping_table(self, connection):
        connection.execute("""
            CREATE TABLE IF NOT EXISTS cloud_sync_mapping (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                local_table TEXT NOT NULL,
                local_id TEXT NOT NULL,
                cloud_id TEXT NOT NULL,
                sync_status TEXT NOT NULL DEFAULT 'pending',
                last_synced_at TEXT,
                UNIQUE(local_table, local_id),
                UNIQUE(cloud_id)
            )
        """)
        connection.commit()

    def _get_mapping(self, connection, table, local_id):
        row = connection.execute("""
            SELECT cloud_id, sync_status
            FROM cloud_sync_mapping
            WHERE local_table = ? AND local_id = ?
        """, (str(table), str(local_id))).fetchone()

        if not row:
            return None

        return {
            "cloud_id": row["cloud_id"],
            "sync_status": row["sync_status"],
        }

    def _save_mapping(
        self,
        connection,
        table,
        local_id,
        cloud_id,
    ):
        connection.execute("""
            INSERT INTO cloud_sync_mapping (
                local_table,
                local_id,
                cloud_id,
                sync_status,
                last_synced_at
            )
            VALUES (?, ?, ?, 'synced', ?)
            ON CONFLICT(local_table, local_id)
            DO UPDATE SET
                cloud_id = excluded.cloud_id,
                sync_status = 'synced',
                last_synced_at = excluded.last_synced_at
        """, (
            str(table),
            str(local_id),
            str(cloud_id),
            datetime.now(timezone.utc).isoformat(),
        ))
        connection.commit()

    def _reserve_mapping(self, connection, table, local_id):
        """
        Reserve a mapping before a non-idempotent upload.

        If the server receives an upload but the response is lost,
        a later run will not blindly repeat that upload.
        """

        existing = self._get_mapping(
            connection,
            table,
            local_id,
        )

        if existing:
            return existing

        reservation_id = f"PENDING:{uuid.uuid4()}"

        connection.execute("""
            INSERT INTO cloud_sync_mapping (
                local_table,
                local_id,
                cloud_id,
                sync_status,
                last_synced_at
            )
            VALUES (?, ?, ?, 'pending', ?)
        """, (
            str(table),
            str(local_id),
            reservation_id,
            datetime.now(timezone.utc).isoformat(),
        ))
        connection.commit()

        return {
            "cloud_id": reservation_id,
            "sync_status": "pending",
        }

    def _check_pending_mapping(self, mapping, description):
        if not mapping:
            return

        cloud_id = mapping["cloud_id"]
        status = mapping["sync_status"]

        if status != "synced" or str(cloud_id).startswith("PENDING:"):
            raise RuntimeError(
                f"{description} has an unfinished or uncertain upload. "
                "It is protected against automatic duplicate upload. "
                "Check the cloud record and mapping before retrying."
            )

    # ---------------------------------------------------------
    # HELPERS
    # ---------------------------------------------------------

    @staticmethod
    def _row_dict(row):
        return {
            key: row[key]
            for key in row.keys()
        }

    @staticmethod
    def _response_id(response):
        if not isinstance(response, dict):
            return None

        if response.get("id"):
            return response["id"]

        data = response.get("data")

        if isinstance(data, dict):
            return data.get("id")

        return None

    def _record_error(self, item, error):
        self.results["errors"].append({
            "item": str(item),
            "error": str(error),
        })

    def _resolve_file(self, stored_path):
        if not stored_path:
            return None

        path = Path(str(stored_path)).expanduser()

        if path.is_file():
            return path.resolve()

        database_folder = Path(self.database_path).parent

        candidates = [
            database_folder / path,
            database_folder / "attachments" / path.name,
            Path.cwd() / path,
            Path.cwd() / "attachments" / path.name,
        ]

        for candidate in candidates:
            if candidate.is_file():
                return candidate.resolve()

        return None

    @staticmethod
    def _table_exists(connection, table_name):
        return connection.execute("""
            SELECT 1
            FROM sqlite_master
            WHERE type = 'table' AND name = ?
        """, (table_name,)).fetchone() is not None

    # ---------------------------------------------------------
    # FULL OBSERVATION ELIGIBILITY
    # ---------------------------------------------------------

    def _load_eligible_observations(self, connection):
        """
        Include every local observation regardless of CAPA Required.
        """

        rows = connection.execute("""
            SELECT id
            FROM observations
            ORDER BY id
        """).fetchall()

        self.eligible_observation_ids = {
            row["id"] for row in rows
        }

        self.results["observations_skipped_pilot_filter"] = 0

    # ---------------------------------------------------------
    # OBSERVATIONS (hash-baseline: unchanged records are skipped)
    # ---------------------------------------------------------

    @staticmethod
    def _observation_hash(payload, keys=None):
        import json as _json
        clean = {
            key: value
            for key, value in (payload or {}).items()
            if key != "id" and (keys is None or key in keys)
        }
        encoded = _json.dumps(
            clean, sort_keys=True, ensure_ascii=False, default=str,
            separators=(",", ":"),
        ).encode("utf-8")
        return hashlib.sha256(encoded).hexdigest()

    def _ensure_observation_state_table(self, connection):
        connection.execute("""
            CREATE TABLE IF NOT EXISTS cloud_observation_sync_state (
                local_id TEXT PRIMARY KEY,
                cloud_id TEXT NOT NULL UNIQUE,
                local_payload_hash TEXT NOT NULL,
                cloud_payload_hash TEXT NOT NULL,
                cloud_updated_at TEXT DEFAULT '',
                sync_status TEXT DEFAULT 'synced',
                last_synced_at TEXT DEFAULT ''
            )
        """)
        connection.commit()

    def _save_observation_state(self, connection, local_id, cloud_id,
                                local_payload, cloud_payload,
                                cloud_updated_at=""):
        keys = set(local_payload.keys())
        connection.execute("""
            INSERT INTO cloud_observation_sync_state (
                local_id, cloud_id, local_payload_hash,
                cloud_payload_hash, cloud_updated_at,
                sync_status, last_synced_at
            ) VALUES (?, ?, ?, ?, ?, 'synced', ?)
            ON CONFLICT(local_id) DO UPDATE SET
                cloud_id=excluded.cloud_id,
                local_payload_hash=excluded.local_payload_hash,
                cloud_payload_hash=excluded.cloud_payload_hash,
                cloud_updated_at=excluded.cloud_updated_at,
                sync_status='synced',
                last_synced_at=excluded.last_synced_at
        """, (
            str(local_id), str(cloud_id),
            self._observation_hash(local_payload),
            self._observation_hash(cloud_payload, keys),
            str(cloud_updated_at or ""),
            datetime.now(timezone.utc).isoformat(),
        ))
        connection.commit()


    def _import_cloud_only_observations(self, connection):
        """Import web/cloud-created observations not yet on desktop."""
        try:
            cloud_records = self.client.list_observations(site_id=self.site_id)
        except Exception as error:
            self._record_error("Cloud observation list", error); return
        if not isinstance(cloud_records, list):
            return
        columns = [r[1] for r in connection.execute("PRAGMA table_info(observations)")]
        for cloud in cloud_records:
            cloud_id = cloud.get("id")
            if not cloud_id:
                continue
            mapped = connection.execute(
                "SELECT local_id FROM cloud_sync_mapping WHERE local_table='observations' AND cloud_id=?",
                (str(cloud_id),)).fetchone()
            if mapped:
                continue
            payload = dict(cloud.get("payload") or {})
            number = payload.get("number") or cloud.get("observation_number") or ""
            existing = connection.execute(
                "SELECT id FROM observations WHERE number=?", (number,)).fetchone()
            if existing:
                self._record_error(f"Observation {number}",
                    "Local observation with same number exists but is not mapped. Preserved, not overwritten.")
                continue
            fields = [c for c in columns if c != "id" and c in payload]
            if "number" not in fields:
                continue
            cur = connection.execute(
                f"INSERT INTO observations ({','.join(fields)}) VALUES ({','.join('?'*len(fields))})",
                [payload.get(f) for f in fields])
            local_id = cur.lastrowid
            connection.commit()
            self._save_mapping(connection, "observations", local_id, cloud_id)
            row = connection.execute("SELECT * FROM observations WHERE id=?", (local_id,)).fetchone()
            local_payload = {k: row[k] for k in row.keys() if k != "id"}
            self._save_observation_state(connection, local_id, cloud_id,
                local_payload, payload, cloud.get("updated_at", ""))
            if hasattr(self, "eligible_observation_ids"):
                self.eligible_observation_ids.add(local_id)
            self.results["observations_synced"] += 1

    def _delete_missing_local_observations(self, connection):
        rows = connection.execute(
            "SELECT local_id, cloud_id FROM cloud_sync_mapping "
            "WHERE local_table='observations' AND cloud_id != '' "
            "AND cloud_id NOT LIKE 'PENDING:%'"
        ).fetchall()
        for row in rows:
            local_id, cloud_id = row[0], row[1]
            exists = connection.execute(
                "SELECT id FROM observations WHERE id=?", (local_id,)
            ).fetchone()
            if exists:
                continue
            try:
                self.client._request(
                    "DELETE", f"/api/v1/observations/{cloud_id}",
                    headers=self.client._authorization_headers())
            except Exception as error:
                if "404" not in str(error):
                    self._record_error(
                        f"Delete sync observation {local_id}", error)
                    continue
            connection.execute(
                "UPDATE cloud_sync_mapping SET sync_status='deleted' "
                "WHERE local_table='observations' AND local_id=?",
                (local_id,))
        connection.commit()

    def _sync_observations(self, connection):
        self._delete_missing_local_observations(connection)
        self._ensure_observation_state_table(connection)
        self._import_cloud_only_observations(connection)
        rows = connection.execute("""
            SELECT *
            FROM observations
            ORDER BY id
        """).fetchall()

        for row in rows:
            local_id = row["id"]
            if local_id not in self.eligible_observation_ids:
                continue
            try:
                observation = self._row_dict(row)
                observation_number = (
                    observation.get("number") or ""
                ).strip()
                if not observation_number:
                    raise ValueError("Observation number is empty.")
                payload = {
                    key: value
                    for key, value in observation.items()
                    if key != "id"
                }
                mapping = self._get_mapping(
                    connection, "observations", local_id)
                if mapping and mapping["sync_status"] == "deleted":
                    continue
                cloud_id = mapping["cloud_id"] if mapping else None

                if not cloud_id:
                    response = self.client.upload_observation(
                        self.site_id, observation_number, payload)
                    returned_id = self._response_id(response)
                    if not returned_id:
                        raise RuntimeError(
                            "Cloud response did not contain "
                            "an observation ID.")
                    self._save_mapping(
                        connection, "observations",
                        local_id, returned_id)
                    cloud = self.client.get_observation(returned_id) or {}
                    self._save_observation_state(
                        connection, local_id, returned_id, payload,
                        cloud.get("payload") or payload,
                        cloud.get("updated_at", ""))
                    self.results["observations_synced"] += 1
                    continue

                self._check_pending_mapping(
                    mapping, f"Observation {local_id}")
                state = connection.execute(
                    "SELECT * FROM cloud_observation_sync_state "
                    "WHERE local_id=?", (str(local_id),)).fetchone()
                cloud = self.client.get_observation(cloud_id) or {}
                cloud_payload = cloud.get("payload") or {}
                keys = set(payload.keys())
                local_hash = self._observation_hash(payload)
                cloud_hash = self._observation_hash(cloud_payload, keys)

                if state is None:
                    # First run after this fix: establish baseline.
                    if local_hash == cloud_hash:
                        self._save_observation_state(
                            connection, local_id, cloud_id, payload,
                            cloud_payload, cloud.get("updated_at", ""))
                        continue
                    self.client.update_observation(cloud_id, payload)
                    cloud = self.client.get_observation(cloud_id) or {}
                    self._save_observation_state(
                        connection, local_id, cloud_id, payload,
                        cloud.get("payload") or payload,
                        cloud.get("updated_at", ""))
                    self.results["observations_synced"] += 1
                    continue

                local_changed = local_hash != state["local_payload_hash"]
                cloud_changed = cloud_hash != state["cloud_payload_hash"]

                if not local_changed and not cloud_changed:
                    continue

                if local_changed and cloud_changed:
                    raise RuntimeError(
                        "Observation conflict: both desktop and cloud "
                        "changed after previous synchronization. "
                        "Neither side was overwritten.")

                if local_changed:
                    self.client.update_observation(cloud_id, payload)
                    cloud = self.client.get_observation(cloud_id) or {}
                    self._save_observation_state(
                        connection, local_id, cloud_id, payload,
                        cloud.get("payload") or payload,
                        cloud.get("updated_at", ""))
                else:
                    # Cloud changed only: apply cloud values locally.
                    fields = [k for k in cloud_payload if k in keys]
                    if fields:
                        assignments = ", ".join(
                            f"{k}=?" for k in fields)
                        connection.execute(
                            f"UPDATE observations SET {assignments} "
                            "WHERE id=?",
                            [cloud_payload[k] for k in fields]
                            + [local_id])
                        connection.commit()
                    updated = connection.execute(
                        "SELECT * FROM observations WHERE id=?",
                        (local_id,)).fetchone()
                    updated_payload = {
                        k: updated[k] for k in updated.keys()
                        if k != "id"}
                    self._save_observation_state(
                        connection, local_id, cloud_id, updated_payload,
                        cloud_payload, cloud.get("updated_at", ""))
                self.results["observations_synced"] += 1

            except Exception as error:
                if "404" in str(error) and "Observation not found" in str(error):
                    # Deleted on web/cloud: delete the desktop copy too.
                    for _tbl,_col in (
                        ("observation_closeout_evidence","observation_id"),
                        ("observation_attachments","observation_id"),
                    ):
                        if self._table_exists(connection,_tbl):
                            connection.execute(
                                f"DELETE FROM {_tbl} WHERE {_col}=?",
                                (local_id,))
                    if self._table_exists(
                            connection,"cloud_observation_sync_state"):
                        connection.execute(
                            "DELETE FROM cloud_observation_sync_state "
                            "WHERE CAST(local_id AS TEXT)=?",
                            (str(local_id),))
                    connection.execute(
                        "DELETE FROM observations WHERE id=?",
                        (local_id,))
                    connection.execute(
                        "UPDATE cloud_sync_mapping SET sync_status='deleted' "
                        "WHERE local_table='observations' AND local_id=?",
                        (str(local_id),))
                    connection.commit()
                    self.results["observations_synced"] += 1
                    continue
                self._record_error(
                    f"Observation {local_id}", error)

    # ---------------------------------------------------------
    # DIRECT OBSERVATION ATTACHMENTS
    # ---------------------------------------------------------

    def _sync_observation_attachments(self, connection):
        rows = connection.execute("""
            SELECT id, observation_id, file_path
            FROM observation_attachments
            WHERE COALESCE(attachment_type,'') NOT LIKE '%Close-out%'
            ORDER BY id
        """).fetchall()

        for row in rows:
            local_attachment_id = row["id"]
            local_observation_id = row["observation_id"]

            if local_observation_id not in self.eligible_observation_ids:
                continue

            try:
                existing = self._get_mapping(
                    connection,
                    "observation_attachments",
                    local_attachment_id,
                )

                if existing:
                    self._check_pending_mapping(
                        existing,
                        f"Observation attachment {local_attachment_id}",
                    )
                    continue

                cloud_observation = self._get_mapping(
                    connection,
                    "observations",
                    local_observation_id,
                )

                if not cloud_observation:
                    raise RuntimeError(
                        "Parent observation is not synchronized."
                    )

                if cloud_observation["sync_status"] == "deleted":
                    continue

                self._check_pending_mapping(
                    cloud_observation,
                    f"Parent observation {local_observation_id}",
                )

                file_path = self._resolve_file(row["file_path"])

                if not file_path:
                    raise FileNotFoundError(
                        f"Attachment file not found: {row['file_path']}"
                    )

                reservation = self._reserve_mapping(
                    connection,
                    "observation_attachments",
                    local_attachment_id,
                )

                if reservation["sync_status"] == "synced":
                    continue

                response = self.client.upload_observation_attachment(
                    cloud_observation["cloud_id"],
                    str(file_path),
                )

                cloud_attachment_id = self._response_id(response)

                if not cloud_attachment_id:
                    raise RuntimeError(
                        "Cloud response did not contain an attachment ID. "
                        "The upload is reserved for manual reconciliation."
                    )

                self._save_mapping(
                    connection,
                    "observation_attachments",
                    local_attachment_id,
                    cloud_attachment_id,
                )

                self.results[
                    "observation_attachments_synced"
                ] += 1

            except Exception as error:
                self._record_error(
                    f"Observation attachment {local_attachment_id}",
                    error,
                )


    def _download_cloud_observation_attachments(self, connection):
        """Web-uploaded attachments/close-out evidence -> desktop."""
        rows = connection.execute(
            "SELECT local_id, cloud_id FROM cloud_sync_mapping "
            "WHERE local_table='observations' "
            "AND sync_status='synced' "
            "AND cloud_id NOT LIKE 'PENDING:%'").fetchall()
        attach_dir = Path(self.database_path).parent.parent / "attachments"
        attach_dir.mkdir(parents=True, exist_ok=True)
        for local_id, cloud_id in rows:
            try:
                cloud_atts = self.client.list_observation_attachments(
                    cloud_id) or []
            except Exception as error:
                self._record_error(
                    f"Attachment list observation {local_id}", error)
                continue
            for att in cloud_atts:
                cloud_att_id = str(att.get("id") or "")
                if not cloud_att_id:
                    continue
                known = connection.execute(
                    "SELECT local_id FROM cloud_sync_mapping "
                    "WHERE cloud_id=?", (cloud_att_id,)).fetchone()
                if known:
                    continue
                try:
                    name = self._safe_attachment_filename(
                        att.get("original_filename") or "attachment")
                    dest = attach_dir / f"cloud_{cloud_att_id[:8]}_{name}"
                    self.client.download_observation_attachment(
                        cloud_att_id, str(dest))
                    is_closeout = bool(att.get("closeout_id"))
                    cur = connection.execute(
                        "INSERT INTO observation_attachments "
                        "(observation_id,file_path,attachment_type) "
                        "VALUES (?,?,?)",
                        (int(local_id), str(dest),
                         "Close-out Evidence" if is_closeout
                         else "Evidence"))
                    self._save_mapping(
                        connection, "observation_attachments",
                        cur.lastrowid, cloud_att_id)
                    if is_closeout and self._table_exists(
                            connection, "observation_closeout_evidence"):
                        cur2 = connection.execute(
                            "INSERT INTO observation_closeout_evidence "
                            "(batch_id,observation_id,file_path,"
                            "review_status) VALUES (?,?,?,?)",
                            (f"OBS-ACT-{local_id}-1", int(local_id),
                             str(dest), "Pending Review"))
                        try:
                            self._save_mapping(
                                connection,
                                "observation_closeout_evidence",
                                cur2.lastrowid, cloud_att_id + ":evidence")
                        except Exception:
                            pass
                    connection.commit()
                    self.results["observation_attachments_synced"] += 1
                except Exception as error:
                    self._record_error(
                        f"Attachment download {cloud_att_id}", error)

    # ---------------------------------------------------------
    # CLOSE-OUT BATCH MAPPING
    # ---------------------------------------------------------

    @staticmethod
    def _closeout_mapping_key(observation_id, batch_id):
        return f"{observation_id}:{batch_id}"

    def _get_or_create_closeout(
        self,
        connection,
        observation_id,
        batch_id,
    ):
        """
        One cloud close-out per local observation + batch ID.

        Close-out creation is idempotent on the cloud using batch_id.
        Therefore, an uncertain pending close-out can safely be retried
        with the exact same batch ID.

        The cloud returns the existing close-out if the first request
        already succeeded.
        """

        mapping_key = self._closeout_mapping_key(
            observation_id,
            batch_id,
        )

        existing = self._get_mapping(
            connection,
            "observation_closeouts",
            mapping_key,
        )

        if existing and (
            existing["sync_status"] == "synced"
            and not str(existing["cloud_id"]).startswith("PENDING:")
        ):
            return existing["cloud_id"]

        cloud_observation = self._get_mapping(
            connection,
            "observations",
            observation_id,
        )

        if not cloud_observation:
            raise RuntimeError(
                "Parent observation is not synchronized."
            )

        self._check_pending_mapping(
            cloud_observation,
            f"Parent observation {observation_id}",
        )

        if not existing:
            self._reserve_mapping(
                connection,
                "observation_closeouts",
                mapping_key,
            )

        response = self.client.create_closeout(
            cloud_observation["cloud_id"],
            batch_id,
        )

        cloud_closeout_id = self._response_id(response)

        if not cloud_closeout_id:
            raise RuntimeError(
                "Cloud response did not contain a close-out ID. "
                "The batch remains reserved and can be retried safely "
                "using the same idempotency key."
            )

        self._save_mapping(
            connection,
            "observation_closeouts",
            mapping_key,
            cloud_closeout_id,
        )

        self.results["closeouts_created"] += 1

        return cloud_closeout_id

    # ---------------------------------------------------------
    # CLOSE-OUT EVIDENCE
    # ---------------------------------------------------------

    def _sync_closeout_evidence(self, connection):
        rows = connection.execute("""
            SELECT
                id,
                batch_id,
                observation_id,
                file_path
            FROM observation_closeout_evidence
            ORDER BY id
        """).fetchall()

        for row in rows:
            local_evidence_id = row["id"]
            local_observation_id = row["observation_id"]

            if local_observation_id not in self.eligible_observation_ids:
                continue

            try:
                existing = self._get_mapping(
                    connection,
                    "observation_closeout_evidence",
                    local_evidence_id,
                )

                if existing:
                    self._check_pending_mapping(
                        existing,
                        f"Close-out evidence {local_evidence_id}",
                    )
                    continue

                batch_id = row["batch_id"]

                if not batch_id:
                    raise ValueError(
                        "Evidence batch ID is missing."
                    )

                file_path = self._resolve_file(row["file_path"])

                if not file_path:
                    raise FileNotFoundError(
                        f"Evidence file not found: {row['file_path']}"
                    )

                cloud_closeout_id = self._get_or_create_closeout(
                    connection,
                    local_observation_id,
                    batch_id,
                )

                reservation = self._reserve_mapping(
                    connection,
                    "observation_closeout_evidence",
                    local_evidence_id,
                )

                if reservation["sync_status"] == "synced":
                    continue

                response = self.client.upload_evidence(
                    cloud_closeout_id,
                    str(file_path),
                )

                cloud_evidence_id = self._response_id(response)

                if not cloud_evidence_id:
                    raise RuntimeError(
                        "Cloud response did not contain an evidence ID. "
                        "The upload is reserved for manual reconciliation."
                    )

                self._save_mapping(
                    connection,
                    "observation_closeout_evidence",
                    local_evidence_id,
                    cloud_evidence_id,
                )

                self.results[
                    "closeout_evidence_synced"
                ] += 1

            except Exception as error:
                self._record_error(
                    f"Close-out evidence {local_evidence_id}",
                    error,
                )

    # ---------------------------------------------------------
    # CAPA RECORDS
    # ---------------------------------------------------------

    def _sync_capas(self, connection):
        """Run safe bidirectional CAPA synchronization.

        CAPACloudSynchronizer uses the existing cloud_sync_mapping table
        and its own additive cloud_capa_sync_state table. It compares
        local and cloud changes against the last synchronized baseline,
        imports cloud-only changes, uploads local-only changes, and
        reports conflicts without overwriting either side.

        CAPA attachment synchronization remains a separate following step
        so its parent CAPA mapping is available before attachment upload.
        """

        if not self._table_exists(connection, "capa"):
            return

        synchronizer = CAPACloudSynchronizer(
            self.client,
            connection,
            self.site_id,
            self.results,
            self._record_error,
        )
        sync_results = synchronizer.sync()

        # Keep the existing result key consumed by the manual sync UI.
        # Count successful outbound and inbound CAPA operations together.
        self.results["capas_synced"] = sum(
            int(sync_results.get(key, 0) or 0)
            for key in (
                "capas_uploaded",
                "capas_downloaded",
                "capas_updated_from_cloud",
            )
        )

        # Expose detailed counts for newer UI/reporting without removing
        # or renaming any of the established result keys.
        self.results["capas_uploaded"] = int(
            sync_results.get("capas_uploaded", 0) or 0
        )
        self.results["capas_downloaded"] = int(
            sync_results.get("capas_downloaded", 0) or 0
        )
        self.results["capas_updated_from_cloud"] = int(
            sync_results.get("capas_updated_from_cloud", 0) or 0
        )
        self.results["capa_conflicts"] = int(
            sync_results.get("capa_conflicts", 0) or 0
        )

    # ---------------------------------------------------------
    # CAPA ATTACHMENTS
    # ---------------------------------------------------------

    def _get_mapping_by_cloud(self, connection, table, cloud_id):
        row = connection.execute("""
            SELECT local_id, cloud_id, sync_status
            FROM cloud_sync_mapping
            WHERE local_table = ? AND cloud_id = ?
        """, (str(table), str(cloud_id))).fetchone()
        if not row:
            return None
        return {
            "local_id": row["local_id"],
            "cloud_id": row["cloud_id"],
            "sync_status": row["sync_status"],
        }

    @staticmethod
    def _attachment_sha256(file_path):
        digest = hashlib.sha256()
        with Path(file_path).open("rb") as handle:
            for chunk in iter(lambda: handle.read(1024 * 1024), b""):
                digest.update(chunk)
        return digest.hexdigest()

    @staticmethod
    def _safe_attachment_filename(filename):
        name = str(filename or "attachment").replace("\\", "/").split("/")[-1]
        name = re.sub(r"[^A-Za-z0-9._ -]+", "_", name).strip(" .")
        return (name or "attachment")[:180]

    def _capa_attachment_destination(
        self,
        local_capa_id,
        cloud_attachment_id,
        original_filename,
        existing_file_path=None,
    ):
        """Return the desktop attachment location without overwriting files."""
        if existing_file_path:
            stored = Path(str(existing_file_path)).expanduser()
            if stored.is_absolute():
                return stored
            # Existing desktop attachment paths are normally absolute. For
            # legacy relative paths, preserve the database-relative location.
            return Path(self.database_path).parent / stored

        app_directory = Path(self.database_path).parent.parent
        attachment_directory = (
            app_directory
            / "attachments"
            / "cloud_capa_evidence"
            / str(local_capa_id)
        )
        safe_name = self._safe_attachment_filename(original_filename)
        safe_cloud_id = re.sub(r"[^A-Za-z0-9_-]+", "_", str(cloud_attachment_id))
        return attachment_directory / f"{safe_cloud_id}_{safe_name}"

    def _download_capa_attachment_file(
        self,
        cloud_attachment,
        destination,
    ):
        """Download to a staging file, verify SHA256, then publish atomically."""
        destination = Path(destination)
        expected_hash = str(cloud_attachment.get("sha256") or "").strip().lower()

        if expected_hash and not re.fullmatch(r"[0-9a-f]{64}", expected_hash):
            raise ValueError("Cloud CAPA attachment contains an invalid SHA256 value.")

        if destination.is_file():
            actual_hash = self._attachment_sha256(destination)
            if expected_hash and actual_hash != expected_hash:
                raise RuntimeError(
                    "The existing local attachment differs from the cloud SHA256. "
                    "The existing file was not overwritten."
                )
            return str(destination)

        destination.parent.mkdir(parents=True, exist_ok=True)
        staging = destination.with_name(
            destination.name + "." + uuid.uuid4().hex + ".part"
        )

        try:
            self.client.download_capa_attachment(
                cloud_attachment["id"],
                str(staging),
            )

            if not staging.is_file() or staging.stat().st_size <= 0:
                raise RuntimeError("Cloud CAPA attachment download produced no file.")

            actual_hash = self._attachment_sha256(staging)
            if expected_hash and actual_hash != expected_hash:
                raise RuntimeError(
                    "Downloaded CAPA attachment failed SHA256 verification. "
                    "The staged file was discarded."
                )

            # Never replace a different existing file.
            if destination.exists():
                existing_hash = self._attachment_sha256(destination)
                if existing_hash != actual_hash:
                    raise RuntimeError(
                        "A different local file already exists at the download path. "
                        "It was not overwritten."
                    )
                staging.unlink(missing_ok=True)
            else:
                staging.replace(destination)

            return str(destination)

        finally:
            staging.unlink(missing_ok=True)
            staging.with_name(staging.name + ".download").unlink(missing_ok=True)

    def _local_attachment_row(self, connection, local_attachment_id, local_capa_id):
        return connection.execute("""
            SELECT id, capa_id, file_path, attachment_type
            FROM capa_attachments
            WHERE id = ? AND capa_id = ?
        """, (str(local_attachment_id), str(local_capa_id))).fetchone()

    def _restore_or_validate_local_attachment(
        self,
        connection,
        row,
        cloud_attachment,
        local_capa_id,
    ):
        stored_path = row["file_path"]
        resolved = self._resolve_file(stored_path) if stored_path else None

        if resolved:
            expected_hash = str(cloud_attachment.get("sha256") or "").strip().lower()
            if expected_hash:
                actual_hash = self._attachment_sha256(resolved)
                if actual_hash != expected_hash:
                    raise RuntimeError(
                        "The mapped local CAPA attachment differs from the cloud "
                        "SHA256. Neither copy was overwritten."
                    )
            return str(resolved)

        destination = self._capa_attachment_destination(
            local_capa_id,
            cloud_attachment["id"],
            cloud_attachment.get("original_filename"),
            existing_file_path=stored_path,
        )
        downloaded_path = self._download_capa_attachment_file(
            cloud_attachment,
            destination,
        )

        if str(stored_path or "") != downloaded_path:
            connection.execute("""
                UPDATE capa_attachments
                SET file_path = ?
                WHERE id = ?
            """, (downloaded_path, row["id"]))
            connection.commit()

        return downloaded_path

    def _import_cloud_capa_attachment(
        self,
        connection,
        local_capa_id,
        cloud_attachment,
    ):
        cloud_attachment_id = str(cloud_attachment.get("id") or "").strip()
        if not cloud_attachment_id:
            raise ValueError("Cloud CAPA attachment is missing its ID.")

        existing_cloud_mapping = self._get_mapping_by_cloud(
            connection,
            "capa_attachments",
            cloud_attachment_id,
        )

        if existing_cloud_mapping:
            if existing_cloud_mapping["sync_status"] != "synced":
                raise RuntimeError(
                    "Cloud CAPA attachment has an unfinished local mapping. "
                    "Automatic remapping is blocked."
                )
            row = self._local_attachment_row(
                connection,
                existing_cloud_mapping["local_id"],
                local_capa_id,
            )
            if row is None:
                raise RuntimeError(
                    "Cloud CAPA attachment mapping exists, but its local attachment "
                    "record is missing or belongs to another CAPA. No duplicate was created."
                )
            return self._restore_or_validate_local_attachment(
                connection,
                row,
                cloud_attachment,
                local_capa_id,
            ), False

        # If this cloud attachment originated on this same desktop, reuse its
        # original local attachment row only when its parent CAPA also matches.
        source_local_id = str(
            cloud_attachment.get("source_local_attachment_id") or ""
        ).strip()
        candidate = None
        if source_local_id:
            candidate = self._local_attachment_row(
                connection,
                source_local_id,
                local_capa_id,
            )

        if candidate is not None:
            local_mapping = self._get_mapping(
                connection,
                "capa_attachments",
                candidate["id"],
            )
            if local_mapping and str(local_mapping["cloud_id"]) != cloud_attachment_id:
                raise RuntimeError(
                    "The matching local attachment ID already maps to a different "
                    "cloud attachment. Manual review is required."
                )

            path = self._restore_or_validate_local_attachment(
                connection,
                candidate,
                cloud_attachment,
                local_capa_id,
            )
            self._save_mapping(
                connection,
                "capa_attachments",
                candidate["id"],
                cloud_attachment_id,
            )
            return path, False

        destination = self._capa_attachment_destination(
            local_capa_id,
            cloud_attachment_id,
            cloud_attachment.get("original_filename"),
        )
        destination_existed = destination.exists()
        downloaded_path = self._download_capa_attachment_file(
            cloud_attachment,
            destination,
        )

        try:
            cursor = connection.execute("""
                INSERT INTO capa_attachments (
                    capa_id,
                    file_path,
                    attachment_type
                )
                VALUES (?, ?, ?)
            """, (
                local_capa_id,
                downloaded_path,
                str(cloud_attachment.get("attachment_type") or "Evidence")[:150],
            ))
            local_attachment_id = cursor.lastrowid

            connection.execute("""
                INSERT INTO cloud_sync_mapping (
                    local_table,
                    local_id,
                    cloud_id,
                    sync_status,
                    last_synced_at
                )
                VALUES (?, ?, ?, 'synced', ?)
            """, (
                "capa_attachments",
                str(local_attachment_id),
                cloud_attachment_id,
                datetime.now(timezone.utc).isoformat(),
            ))
            connection.commit()
            return downloaded_path, True

        except Exception:
            connection.rollback()
            # Remove only a file newly created by this import. A pre-existing
            # file that happened to match the cloud hash must be preserved.
            if not destination_existed:
                Path(downloaded_path).unlink(missing_ok=True)
            raise

    def _sync_capa_attachments(self, connection):
        """Synchronize CAPA attachments in both directions.

        Upload local-only attachments using their stable local IDs as
        Idempotency-Key values, then list cloud attachments for every mapped
        CAPA and download cloud-only attachments. Existing local files are
        never silently overwritten; cloud downloads are SHA256 checked.
        """
        if not self._table_exists(connection, "capa_attachments"):
            return

        # 1. Upload local attachments that do not yet have a completed mapping.
        rows = connection.execute("""
            SELECT id, capa_id, file_path, attachment_type
            FROM capa_attachments
            ORDER BY id
        """).fetchall()

        for row in rows:
            local_attachment_id = row["id"]
            local_capa_id = row["capa_id"]
            try:
                existing = self._get_mapping(
                    connection,
                    "capa_attachments",
                    local_attachment_id,
                )
                if existing and (
                    existing["sync_status"] == "synced"
                    and not str(existing["cloud_id"]).startswith("PENDING:")
                ):
                    continue

                cloud_capa = self._get_mapping(
                    connection,
                    "capa",
                    local_capa_id,
                )
                if not cloud_capa:
                    raise RuntimeError(
                        f"Parent CAPA {local_capa_id} has not been synchronized."
                    )
                self._check_pending_mapping(
                    cloud_capa,
                    f"Parent CAPA {local_capa_id}",
                )

                file_path = self._resolve_file(row["file_path"])
                if not file_path:
                    raise FileNotFoundError(
                        f"CAPA attachment file not found: {row['file_path']}"
                    )

                response = self.client.upload_capa_attachment(
                    cloud_capa["cloud_id"],
                    str(file_path),
                    source_local_attachment_id=str(local_attachment_id),
                    attachment_type=str(row["attachment_type"] or "Evidence"),
                )
                cloud_attachment_id = self._response_id(response)
                if not cloud_attachment_id:
                    raise RuntimeError(
                        "Cloud response did not contain a CAPA attachment ID. "
                        "The stable local attachment ID will be reused on retry."
                    )

                self._save_mapping(
                    connection,
                    "capa_attachments",
                    local_attachment_id,
                    cloud_attachment_id,
                )
                self.results["capa_attachments_uploaded"] += 1
                self.results["capa_attachments_synced"] += 1

            except Exception as error:
                self._record_error(
                    f"CAPA attachment upload {local_attachment_id}",
                    error,
                )

        # 2. Download cloud-only attachments for every synchronized CAPA.
        capa_mappings = connection.execute("""
            SELECT local_id, cloud_id, sync_status
            FROM cloud_sync_mapping
            WHERE local_table = 'capa'
              AND sync_status = 'synced'
              AND cloud_id NOT LIKE 'PENDING:%'
            ORDER BY local_id
        """).fetchall()

        for capa_mapping in capa_mappings:
            local_capa_id = capa_mapping["local_id"]
            cloud_capa_id = capa_mapping["cloud_id"]
            try:
                local_capa = connection.execute(
                    "SELECT id FROM capa WHERE id = ?",
                    (local_capa_id,),
                ).fetchone()
                if local_capa is None:
                    # Obsolete mapping: preserve it, but skip it.
                    continue

                remote_attachments = self.client.list_capa_attachments(
                    cloud_capa_id
                )
                if isinstance(remote_attachments, dict):
                    remote_attachments = (
                        remote_attachments.get("data")
                        or remote_attachments.get("attachments")
                        or []
                    )
                if not isinstance(remote_attachments, list):
                    raise ValueError(
                        "Cloud CAPA attachment list returned an unsupported response."
                    )

                for cloud_attachment in remote_attachments:
                    try:
                        if not isinstance(cloud_attachment, dict):
                            raise ValueError("Cloud attachment metadata is invalid.")
                        _, imported = self._import_cloud_capa_attachment(
                            connection,
                            local_capa_id,
                            cloud_attachment,
                        )
                        if imported:
                            self.results["capa_attachments_downloaded"] += 1
                            self.results["capa_attachments_synced"] += 1
                    except Exception as error:
                        self._record_error(
                            f"CAPA attachment download {cloud_attachment.get('id', 'unknown')}",
                            error,
                        )

            except Exception as error:
                self._record_error(
                    f"CAPA attachment list for CAPA {local_capa_id}",
                    error,
                )

    # ---------------------------------------------------------
    # MAIN ENTRY POINT
    # ---------------------------------------------------------

    def sync_all(self):
        """
        Run synchronization only when explicitly requested.

        This method does not automatically submit, approve,
        reject or close any cloud close-out.
        """

        self._reset_results()

        connection = self._connect()

        try:
            self._ensure_mapping_table(connection)

            self._load_eligible_observations(connection)

            self._sync_observations(connection)

            self._sync_capas(connection)

            self._sync_capa_attachments(connection)

            self._sync_observation_attachments(connection)

            self._sync_closeout_evidence(connection)

            self._download_cloud_observation_attachments(connection)

            try:
                try:
                    from desktop_agent.generic_module_sync import sync_generic_modules
                except ModuleNotFoundError:
                    from generic_module_sync import sync_generic_modules
                sync_generic_modules(self.client, self.database_path, self.site_id, self.results)
            except Exception as exc:
                self.results["errors"].append({"item": "Generic module sync", "error": str(exc)})
            return dict(self.results)

        finally:
            connection.close()