"""
HSE CAPA Bidirectional Cloud Synchronization.

Safely synchronizes CAPA records between the offline desktop
SQLite database and the FastAPI cloud backend.

Safety rules:
- Never delete local CAPA records.
- Never overwrite an unrelated local primary key.
- Never blindly overwrite unsynchronized local changes.
- Never automatically approve, reject, submit or close CAPAs.
- Preserve complete CAPA payload fields.
- Preserve existing cloud_sync_mapping records.
- Track conflicts and pending observation relationships separately.
- Update existing cloud records using their cloud UUID.
"""

import hashlib
import json

from datetime import datetime, timezone


class CAPACloudSynchronizer:

    STATE_TABLE = "cloud_capa_sync_state"

    def __init__(
        self,
        client,
        connection,
        site_id,
        results,
        record_error=None,
    ):
        self.client = client
        self.connection = connection
        self.site_id = str(site_id)
        self.results = results
        self.record_error = record_error

        self.results.setdefault("capas_uploaded", 0)
        self.results.setdefault("capas_downloaded", 0)
        self.results.setdefault("capas_updated_from_cloud", 0)
        self.results.setdefault("capa_conflicts", 0)

    # ---------------------------------------------------------
    # DATABASE INITIALIZATION
    # ---------------------------------------------------------

    def ensure_state_table(self):

        self.connection.execute(f"""
            CREATE TABLE IF NOT EXISTS {self.STATE_TABLE} (
                local_id TEXT PRIMARY KEY,
                cloud_id TEXT NOT NULL UNIQUE,
                local_payload_hash TEXT NOT NULL,
                cloud_updated_at TEXT DEFAULT '',
                cloud_observation_id TEXT DEFAULT '',
                local_linked_observation_id TEXT DEFAULT '',
                sync_status TEXT DEFAULT 'synced',
                conflict_reason TEXT DEFAULT '',
                last_synced_at TEXT DEFAULT ''
            )
        """)

        self.connection.commit()

    # ---------------------------------------------------------
    # GENERAL HELPERS
    # ---------------------------------------------------------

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

    @staticmethod
    def _payload_hash(payload):

        # Observation relationships are tracked separately because
        # SQLite observation IDs are local to each desktop database.

        clean = {
            key: value
            for key, value in (payload or {}).items()
            if key not in ("id", "linked_observation_id")
        }

        encoded = json.dumps(
            clean,
            sort_keys=True,
            ensure_ascii=False,
            default=str,
            separators=(",", ":"),
        ).encode("utf-8")

        return hashlib.sha256(encoded).hexdigest()

    @staticmethod
    def _timestamp(value):

        return "" if value is None else str(value)

    def _record_error(self, item, error):

        if self.record_error:
            self.record_error(item, error)
        else:
            self.results.setdefault("errors", []).append({
                "item": str(item),
                "error": str(error),
            })

    def _conflict(self, local_id, cloud_id, reason):

        self.results["capa_conflicts"] += 1

        self.connection.execute(f"""
            UPDATE {self.STATE_TABLE}
            SET
                sync_status = 'conflict',
                conflict_reason = ?
            WHERE local_id = ?
        """, (str(reason), str(local_id)))

        self.connection.commit()

        self._record_error(
            f"CAPA conflict {local_id} / {cloud_id}",
            reason,
        )

    # ---------------------------------------------------------
    # LOCAL DATABASE HELPERS
    # ---------------------------------------------------------

    def _local_columns(self):

        rows = self.connection.execute(
            "PRAGMA table_info(capa)"
        ).fetchall()

        return {row["name"] for row in rows}

    def _get_local(self, local_id):

        return self.connection.execute("""
            SELECT *
            FROM capa
            WHERE id = ?
        """, (local_id,)).fetchone()

    def _get_local_by_number(self, number):

        return self.connection.execute("""
            SELECT *
            FROM capa
            WHERE number = ?
        """, (str(number),)).fetchone()

    @staticmethod
    def _local_payload(row):

        return {
            key: row[key]
            for key in row.keys()
            if key != "id"
        }

    # ---------------------------------------------------------
    # CLOUD MAPPING
    # ---------------------------------------------------------

    def _mapping_by_local(self, local_id):

        return self.connection.execute("""
            SELECT *
            FROM cloud_sync_mapping
            WHERE local_table = 'capa'
              AND local_id = ?
        """, (str(local_id),)).fetchone()

    def _mapping_by_cloud(self, cloud_id):

        # Recognize pending mappings too. A pending mapping must
        # never be mistaken for a new cloud record.

        return self.connection.execute("""
            SELECT *
            FROM cloud_sync_mapping
            WHERE local_table = 'capa'
              AND cloud_id = ?
        """, (str(cloud_id),)).fetchone()

    def _save_mapping(self, local_id, cloud_id):

        local_id = str(local_id)
        cloud_id = str(cloud_id)

        existing_local = self._mapping_by_local(local_id)
        existing_cloud = self._mapping_by_cloud(cloud_id)

        if existing_local:

            if str(existing_local["cloud_id"]) != cloud_id:
                raise RuntimeError(
                    f"Local CAPA {local_id} already maps to "
                    "a different cloud record."
                )

            self.connection.execute("""
                UPDATE cloud_sync_mapping
                SET sync_status = 'synced',
                    last_synced_at = ?
                WHERE local_table = 'capa'
                  AND local_id = ?
            """, (
                datetime.now(timezone.utc).isoformat(),
                local_id,
            ))

            self.connection.commit()
            return

        if existing_cloud:

            if str(existing_cloud["local_id"]) != local_id:
                raise RuntimeError(
                    f"Cloud CAPA {cloud_id} already maps to "
                    "another local record."
                )

            self.connection.execute("""
                UPDATE cloud_sync_mapping
                SET sync_status = 'synced',
                    last_synced_at = ?
                WHERE local_table = 'capa'
                  AND cloud_id = ?
            """, (
                datetime.now(timezone.utc).isoformat(),
                cloud_id,
            ))

            self.connection.commit()
            return

        self.connection.execute("""
            INSERT INTO cloud_sync_mapping (
                local_table,
                local_id,
                cloud_id,
                sync_status,
                last_synced_at
            )
            VALUES (?, ?, ?, 'synced', ?)
        """, (
            "capa",
            local_id,
            cloud_id,
            datetime.now(timezone.utc).isoformat(),
        ))

        self.connection.commit()

    # ---------------------------------------------------------
    # OBSERVATION RELATIONSHIPS
    # ---------------------------------------------------------

    def _cloud_observation_for_local(self, local_observation_id):

        if local_observation_id in (None, ""):
            return None

        row = self.connection.execute("""
            SELECT cloud_id, sync_status
            FROM cloud_sync_mapping
            WHERE local_table = 'observations'
              AND local_id = ?
        """, (str(local_observation_id),)).fetchone()

        if not row or row["sync_status"] != "synced":
            return None

        cloud_id = str(row["cloud_id"])

        if cloud_id.startswith("PENDING:"):
            return None

        return cloud_id

    def _local_observation_for_cloud(self, cloud_observation_id):

        if not cloud_observation_id:
            return None

        row = self.connection.execute("""
            SELECT local_id
            FROM cloud_sync_mapping
            WHERE local_table = 'observations'
              AND cloud_id = ?
              AND sync_status = 'synced'
        """, (str(cloud_observation_id),)).fetchone()

        if not row:
            return None

        try:
            return int(row["local_id"])
        except (ValueError, TypeError):
            return None

    # ---------------------------------------------------------
    # STATE MANAGEMENT
    # ---------------------------------------------------------

    def _get_state(self, local_id):

        return self.connection.execute(f"""
            SELECT *
            FROM {self.STATE_TABLE}
            WHERE local_id = ?
        """, (str(local_id),)).fetchone()

    def _save_state(
        self,
        local_id,
        cloud_id,
        payload_hash,
        cloud_updated_at,
        cloud_observation_id=None,
        local_linked_observation_id=None,
    ):

        now = datetime.now(timezone.utc).isoformat()

        self.connection.execute(f"""
            INSERT INTO {self.STATE_TABLE} (
                local_id,
                cloud_id,
                local_payload_hash,
                cloud_updated_at,
                cloud_observation_id,
                local_linked_observation_id,
                sync_status,
                conflict_reason,
                last_synced_at
            )
            VALUES (?, ?, ?, ?, ?, ?, 'synced', '', ?)

            ON CONFLICT(local_id)
            DO UPDATE SET
                cloud_id = excluded.cloud_id,
                local_payload_hash = excluded.local_payload_hash,
                cloud_updated_at = excluded.cloud_updated_at,
                cloud_observation_id = excluded.cloud_observation_id,
                local_linked_observation_id =
                    excluded.local_linked_observation_id,
                sync_status = 'synced',
                conflict_reason = '',
                last_synced_at = excluded.last_synced_at
        """, (
            str(local_id),
            str(cloud_id),
            str(payload_hash),
            self._timestamp(cloud_updated_at),
            str(cloud_observation_id or ""),
            str(local_linked_observation_id or ""),
            now,
        ))

        self.connection.commit()

    # ---------------------------------------------------------
    # CLOUD RESPONSE NORMALIZATION
    # ---------------------------------------------------------

    @staticmethod
    def _remote_payload(remote):

        payload = remote.get("payload")

        if not isinstance(payload, dict):
            raise ValueError(
                "Cloud CAPA payload is missing or invalid."
            )

        return dict(payload)

    # ---------------------------------------------------------
    # APPLY CLOUD DATA TO LOCAL DATABASE
    # ---------------------------------------------------------

    def _apply_remote(self, remote, local_id=None, insert=False):

        payload = self._remote_payload(remote)
        columns = self._local_columns()

        values = {
            key: value
            for key, value in payload.items()
            if key in columns and key != "id"
        }

        cloud_observation_id = remote.get(
            "cloud_observation_id"
        )

        if cloud_observation_id:

            resolved_observation = (
                self._local_observation_for_cloud(
                    cloud_observation_id
                )
            )

            if resolved_observation is not None:
                values["linked_observation_id"] = (
                    resolved_observation
                )

            elif insert:
                # Never copy another desktop's local SQLite ID.
                # The cloud relationship is retained in sync state.
                values["linked_observation_id"] = None

            # For updates, leave the existing local relationship
            # untouched until the cloud observation is mapped.

        else:
            values["linked_observation_id"] = None

        if insert:

            source_local_id = remote.get("source_local_id")

            try:
                preferred_id = int(source_local_id)
            except (ValueError, TypeError):
                preferred_id = None

            if preferred_id is not None and preferred_id > 0:
                if self._get_local(preferred_id) is not None:
                    preferred_id = None

            insert_values = dict(values)

            if preferred_id is not None:
                insert_values["id"] = preferred_id

            if not insert_values:
                raise ValueError(
                    "Cloud CAPA contains no fields supported "
                    "by the local CAPA table."
                )

            keys = list(insert_values.keys())

            quoted = ", ".join(
                '"' + key + '"'
                for key in keys
            )

            placeholders = ", ".join("?" for _ in keys)

            cursor = self.connection.execute(
                f"""
                INSERT INTO capa ({quoted})
                VALUES ({placeholders})
                """,
                [insert_values[key] for key in keys],
            )

            local_id = (
                preferred_id
                if preferred_id is not None
                else cursor.lastrowid
            )

        else:

            if not values:
                return local_id

            assignments = ", ".join(
                '"' + key + '" = ?'
                for key in values
            )

            self.connection.execute(
                f"""
                UPDATE capa
                SET {assignments}
                WHERE id = ?
                """,
                list(values.values()) + [local_id],
            )

        self.connection.commit()

        return local_id

    # ---------------------------------------------------------
    # RETRY PENDING OBSERVATION RELATIONSHIPS
    # ---------------------------------------------------------

    def _retry_pending_observation_links(self):

        states = self.connection.execute(f"""
            SELECT *
            FROM {self.STATE_TABLE}
            WHERE sync_status = 'synced'
              AND cloud_observation_id != ''
        """).fetchall()

        for state in states:

            local_id = state["local_id"]
            cloud_observation_id = state["cloud_observation_id"]

            try:

                local_row = self._get_local(local_id)

                if local_row is None:
                    continue

                current_link = str(
                    local_row["linked_observation_id"] or ""
                )

                previous_link = str(
                    state["local_linked_observation_id"] or ""
                )

                # Do not overwrite a local relationship changed
                # by the user since the last successful sync.
                if current_link != previous_link:
                    continue

                resolved_id = self._local_observation_for_cloud(
                    cloud_observation_id
                )

                if resolved_id is None:
                    continue

                if current_link == str(resolved_id):
                    continue

                self.connection.execute("""
                    UPDATE capa
                    SET linked_observation_id = ?
                    WHERE id = ?
                """, (resolved_id, local_id))

                self.connection.execute(f"""
                    UPDATE {self.STATE_TABLE}
                    SET local_linked_observation_id = ?,
                        last_synced_at = ?
                    WHERE local_id = ?
                """, (
                    str(resolved_id),
                    datetime.now(timezone.utc).isoformat(),
                    str(local_id),
                ))

                self.connection.commit()

            except Exception as error:

                self._record_error(
                    f"CAPA observation link {local_id}",
                    error,
                )

    # ---------------------------------------------------------
    # SAFE LOCAL UPLOAD / CLOUD UPDATE
    # ---------------------------------------------------------

    def _upload_local(self, row):

        local_id = row["id"]
        payload = self._local_payload(row)

        number = str(payload.get("number") or "").strip()

        if not number:
            raise ValueError("CAPA number is missing.")

        cloud_observation_id = (
            self._cloud_observation_for_local(
                payload.get("linked_observation_id")
            )
        )

        if payload.get("linked_observation_id") not in (None, ""):
            if not cloud_observation_id:
                raise RuntimeError(
                    "Linked observation is not synchronized. "
                    "CAPA upload has been deferred."
                )

        # IMPORTANT:
        # If this CAPA already has a cloud mapping, update that
        # exact cloud record. Do not POST another CAPA.
        existing_mapping = self._mapping_by_local(local_id)

        if existing_mapping:

            cloud_id = str(existing_mapping["cloud_id"])

            if (
                existing_mapping["sync_status"] != "synced"
                or cloud_id.startswith("PENDING:")
            ):
                raise RuntimeError(
                    "CAPA has an unfinished or uncertain cloud "
                    "mapping. Automatic update is blocked."
                )

            response = self.client.update_capa(
                cloud_id,
                payload,
                cloud_observation_id=cloud_observation_id,
            )

        else:

            response = self.client.upload_capa(
                self.site_id,
                str(local_id),
                number,
                payload,
                cloud_observation_id=cloud_observation_id,
            )

            cloud_id = self._response_id(response)

            if not cloud_id:
                raise RuntimeError(
                    "CAPA upload response did not contain a cloud ID."
                )

        self._save_mapping(local_id, cloud_id)

        returned_timestamp = (
            response.get("updated_at", "")
            if isinstance(response, dict)
            else ""
        )

        self._save_state(
            local_id=local_id,
            cloud_id=cloud_id,
            payload_hash=self._payload_hash(payload),
            cloud_updated_at=returned_timestamp,
            cloud_observation_id=cloud_observation_id,
            local_linked_observation_id=payload.get(
                "linked_observation_id"
            ),
        )

        self.results["capas_uploaded"] += 1

    # ---------------------------------------------------------
    # PROCESS EXISTING MAPPED CAPA
    # ---------------------------------------------------------

    def _process_existing(self, remote, local_row, mapping):

        local_id = local_row["id"]
        cloud_id = str(remote["id"])

        local_payload = self._local_payload(local_row)
        remote_payload = self._remote_payload(remote)

        local_hash = self._payload_hash(local_payload)
        remote_hash = self._payload_hash(remote_payload)

        state = self._get_state(local_id)

        cloud_updated_at = self._timestamp(
            remote.get("updated_at")
        )

        cloud_observation_id = str(
            remote.get("cloud_observation_id") or ""
        )

        local_link_id = str(
            local_payload.get("linked_observation_id") or ""
        )

        # Legacy mapping without a previous synchronization baseline.
        if state is None:

            if (
                str(local_payload.get("number") or "")
                == str(remote.get("capa_number") or "")
                and local_hash == remote_hash
            ):

                self._save_state(
                    local_id,
                    cloud_id,
                    local_hash,
                    cloud_updated_at,
                    cloud_observation_id,
                    local_link_id,
                )

                return

            self._record_error(
                f"CAPA {local_id}",
                "Legacy mapping has no safe synchronization "
                "baseline. Local and cloud records differ. "
                "Neither record was overwritten.",
            )

            self.results["capa_conflicts"] += 1
            return

        if state["sync_status"] == "conflict":

            self._record_error(
                f"CAPA {local_id}",
                "CAPA has an unresolved synchronization conflict."
            )

            self.results["capa_conflicts"] += 1
            return

        local_changed = (
            local_hash != state["local_payload_hash"]
        )

        cloud_changed = (
            cloud_updated_at
            != self._timestamp(state["cloud_updated_at"])
            or remote_hash != state["local_payload_hash"]
        )

        local_link_changed = (
            local_link_id
            != str(state["local_linked_observation_id"] or "")
        )

        cloud_link_changed = (
            cloud_observation_id
            != str(state["cloud_observation_id"] or "")
        )

        local_modified = local_changed or local_link_changed
        cloud_modified = cloud_changed or cloud_link_changed

        # Both sides changed: preserve both and require resolution.
        if local_modified and cloud_modified:

            self._conflict(
                local_id,
                cloud_id,
                "Both local and cloud CAPA records changed "
                "after the previous synchronization. "
                "Manual conflict resolution is required.",
            )

            return

        # Only the local record changed.
        if local_modified:

            linked_id = local_payload.get(
                "linked_observation_id"
            )

            if linked_id not in (None, ""):

                if not self._cloud_observation_for_local(linked_id):

                    self._conflict(
                        local_id,
                        cloud_id,
                        "Changed linked observation has no "
                        "synchronized cloud mapping.",
                    )

                    return

            self._upload_local(local_row)
            return

        # Only the cloud record changed.
        if cloud_modified:

            try:

                self._apply_remote(
                    remote,
                    local_id=local_id,
                    insert=False,
                )

                updated_row = self._get_local(local_id)
                updated_payload = self._local_payload(updated_row)

                updated_link = str(
                    updated_payload.get("linked_observation_id") or ""
                )

                self._save_state(
                    local_id,
                    cloud_id,
                    self._payload_hash(updated_payload),
                    cloud_updated_at,
                    cloud_observation_id,
                    updated_link,
                )

                self.results["capas_updated_from_cloud"] += 1

            except Exception as error:

                self._record_error(
                    f"CAPA {local_id}",
                    error,
                )

    # ---------------------------------------------------------
    # CLOUD RECORD DISCOVERY AND IMPORT
    # ---------------------------------------------------------

    def _find_local_candidate(self, remote):

        source_local_id = remote.get("source_local_id")
        number = str(remote.get("capa_number") or "").strip()

        # The original local ID is a candidate only if its CAPA
        # number also matches the remote CAPA number.
        if source_local_id not in (None, ""):

            try:
                local = self._get_local(int(source_local_id))
            except (ValueError, TypeError):
                local = None

            if local is not None:

                if str(local["number"] or "").strip() == number:
                    return local

                # The original ID belongs to an unrelated local
                # record. Continue searching by CAPA number.

        if number:
            return self._get_local_by_number(number)

        return None

    def _import_remote(self, remote):

        cloud_id = str(remote["id"])

        number = str(
            remote.get("capa_number") or ""
        ).strip()

        if not number:
            raise ValueError("Cloud CAPA has no CAPA number.")

        candidate = self._find_local_candidate(remote)

        if candidate:

            local_id = candidate["id"]

            local_payload = self._local_payload(candidate)
            remote_payload = self._remote_payload(remote)

            if (
                str(local_payload.get("number") or "").strip()
                == number
                and self._payload_hash(local_payload)
                == self._payload_hash(remote_payload)
            ):

                self._save_mapping(local_id, cloud_id)

                self._save_state(
                    local_id,
                    cloud_id,
                    self._payload_hash(local_payload),
                    remote.get("updated_at", ""),
                    remote.get("cloud_observation_id"),
                    local_payload.get("linked_observation_id"),
                )

                return

            self._record_error(
                f"CAPA {number}",
                "A local record with this CAPA number already "
                "exists but its contents do not safely match "
                "the cloud record. The local record was preserved.",
            )

            self.results["capa_conflicts"] += 1
            return

        # A conflicting original source ID is not reused.
        # SQLite assigns a new ID if the original is occupied.
        local_id = self._apply_remote(
            remote,
            insert=True,
        )

        self._save_mapping(local_id, cloud_id)

        local_row = self._get_local(local_id)
        local_payload = self._local_payload(local_row)

        self._save_state(
            local_id,
            cloud_id,
            self._payload_hash(local_payload),
            remote.get("updated_at", ""),
            remote.get("cloud_observation_id"),
            local_payload.get("linked_observation_id"),
        )

        self.results["capas_downloaded"] += 1

    # ---------------------------------------------------------
    # MAIN SYNCHRONIZATION
    # ---------------------------------------------------------

    def sync(self):

        self.ensure_state_table()

        cloud_records = self.client.list_capas(
            site_id=self.site_id
        )

        if not isinstance(cloud_records, list):
            raise RuntimeError(
                "Cloud CAPA list returned an invalid response."
            )

        processed_local_ids = set()

        # Observation synchronization happens before CAPA
        # synchronization in the engine. Retry pending links.
        self._retry_pending_observation_links()

        # -----------------------------------------------------
        # 1. PROCESS ALL CLOUD RECORDS
        # -----------------------------------------------------

        for remote in cloud_records:

            if not isinstance(remote, dict):
                continue

            cloud_id = remote.get("id")

            if not cloud_id:
                continue

            try:

                mapping = self._mapping_by_cloud(cloud_id)

                if mapping:

                    local_id = mapping["local_id"]
                    local_row = self._get_local(local_id)

                    if local_row is None:

                        # Obsolete mapping: preserve it, but skip it.
                        continue

                    processed_local_ids.add(str(local_id))

                    self._process_existing(
                        remote,
                        local_row,
                        mapping,
                    )

                    continue

                self._import_remote(remote)

                candidate = self._find_local_candidate(remote)

                if candidate:
                    processed_local_ids.add(str(candidate["id"]))

                mapped = self._mapping_by_cloud(cloud_id)

                if mapped:
                    processed_local_ids.add(str(mapped["local_id"]))

            except Exception as error:

                self._record_error(
                    f"Cloud CAPA {cloud_id}",
                    error,
                )

        # -----------------------------------------------------
        # 2. UPLOAD NEW LOCAL RECORDS
        # -----------------------------------------------------

        local_rows = self.connection.execute("""
            SELECT *
            FROM capa
            ORDER BY id
        """).fetchall()

        for row in local_rows:

            local_id = row["id"]

            try:

                if str(local_id) in processed_local_ids:
                    continue

                mapping = self._mapping_by_local(local_id)

                if mapping:

                    # Existing mappings are never recreated blindly.
                    if mapping["sync_status"] != "synced":

                        self._record_error(
                            f"CAPA {local_id}",
                            "CAPA has a pending or uncertain "
                            "cloud synchronization mapping.",
                        )

                    continue

                self._upload_local(row)

            except Exception as error:

                self._record_error(
                    f"Local CAPA {local_id}",
                    error,
                )

        return dict(self.results)