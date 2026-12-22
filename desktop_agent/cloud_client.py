File: "desktop_agent/cloud_client.py"

"""
HSE Cloud Desktop Agent - FastAPI Client.

The desktop application remains fully usable offline.
This client communicates with the separate HSE Cloud backend.
"""

import json
import mimetypes
import urllib.error
import urllib.parse
import urllib.request
import uuid
from pathlib import Path

from desktop_agent.secure_storage import (
    save_device_credential,
    get_device_credential,
)


class HSECloudError(Exception):
    """Raised when an HSE Cloud API request fails."""


class HSECloudClient:
    def __init__(self, base_url, timeout=60):
        self.base_url = str(base_url).strip().rstrip("/")
        self.timeout = timeout
        self.access_token = None

        if not self.base_url.startswith(("http://", "https://")):
            raise ValueError(
                "Cloud API address must start with http:// or https://"
            )

    # ---------------------------------------------------------
    # CORE HTTP REQUESTS
    # ---------------------------------------------------------

    def _error_message(self, exc):
        try:
            body = exc.read().decode("utf-8", errors="replace")
            data = json.loads(body)
            detail = data.get("detail", data)
            return str(detail)
        except Exception:
            return str(exc)

    def _request(self, method, endpoint, data=None, headers=None):
        request_headers = {
            "Accept": "application/json",
        }

        if data is not None:
            request_headers["Content-Type"] = "application/json"

        if headers:
            request_headers.update(headers)

        body = None
        if data is not None:
            body = json.dumps(
                data,
                ensure_ascii=False,
            ).encode("utf-8")

        request = urllib.request.Request(
            self.base_url + endpoint,
            data=body,
            headers=request_headers,
            method=method.upper(),
        )

        try:
            with urllib.request.urlopen(
                request,
                timeout=self.timeout,
            ) as response:
                raw = response.read()

                if not raw:
                    return {}

                content_type = response.headers.get(
                    "Content-Type", ""
                )

                if "application/json" in content_type:
                    return json.loads(raw.decode("utf-8"))

                return raw

        except urllib.error.HTTPError as exc:
            raise HSECloudError(
                f"Cloud API returned HTTP {exc.code}: "
                f"{self._error_message(exc)}"
            ) from exc

        except urllib.error.URLError as exc:
            raise HSECloudError(
                f"Could not connect to HSE Cloud: {exc.reason}"
            ) from exc

        except TimeoutError as exc:
            raise HSECloudError(
                "Connection to HSE Cloud timed out."
            ) from exc

        except json.JSONDecodeError as exc:
            raise HSECloudError(
                "The cloud server returned an invalid response."
            ) from exc

    def _authorization_headers(self):
        if not self.access_token:
            raise HSECloudError(
                "Please log in before performing this operation."
            )

        return {
            "Authorization": f"Bearer {self.access_token}"
        }

    def _request_file(
        self,
        endpoint,
        file_path,
        method="POST",
        extra_headers=None,
    ):
        """Send a file using multipart/form-data."""

        path = Path(file_path)

        if not path.is_file():
            raise FileNotFoundError(
                f"Attachment file not found: {path}"
            )

        filename = path.name.replace('"', "_")
        content_type = (
            mimetypes.guess_type(filename)[0]
            or "application/octet-stream"
        )

        boundary = "----HSECloud" + uuid.uuid4().hex
        file_bytes = path.read_bytes()

        body = (
            f"--{boundary}\r\n"
            f'Content-Disposition: form-data; name="file"; '
            f'filename="{filename}"\r\n'
            f"Content-Type: {content_type}\r\n\r\n"
        ).encode("utf-8")

        body += file_bytes
        body += f"\r\n--{boundary}--\r\n".encode("utf-8")

        headers = {
            **self._authorization_headers(),
            "Accept": "application/json",
            "Content-Type": f"multipart/form-data; boundary={boundary}",
        }

        if extra_headers:
            headers.update(extra_headers)

        request = urllib.request.Request(
            self.base_url + endpoint,
            data=body,
            headers=headers,
            method=method.upper(),
        )

        try:
            with urllib.request.urlopen(
                request,
                timeout=self.timeout,
            ) as response:
                raw = response.read()
                return json.loads(raw.decode("utf-8")) if raw else {}

        except urllib.error.HTTPError as exc:
            raise HSECloudError(
                f"Cloud file upload returned HTTP {exc.code}: "
                f"{self._error_message(exc)}"
            ) from exc

        except urllib.error.URLError as exc:
            raise HSECloudError(
                f"Could not upload attachment: {exc.reason}"
            ) from exc

    def _request_download(self, endpoint, destination):
        """Download a cloud attachment safely to a local file."""

        destination = Path(destination)
        destination.parent.mkdir(parents=True, exist_ok=True)

        request = urllib.request.Request(
            self.base_url + endpoint,
            headers={
                **self._authorization_headers(),
                "Accept": "application/octet-stream",
            },
            method="GET",
        )

        temporary = destination.with_name(
            destination.name + ".download"
        )

        try:
            with urllib.request.urlopen(
                request,
                timeout=self.timeout,
            ) as response:
                content = response.read()

            if not content:
                raise HSECloudError(
                    "The cloud returned an empty attachment."
                )

            temporary.write_bytes(content)
            temporary.replace(destination)
            return str(destination)

        except urllib.error.HTTPError as exc:
            temporary.unlink(missing_ok=True)
            raise HSECloudError(
                f"Cloud download returned HTTP {exc.code}: "
                f"{self._error_message(exc)}"
            ) from exc

        except urllib.error.URLError as exc:
            temporary.unlink(missing_ok=True)
            raise HSECloudError(
                f"Could not download attachment: {exc.reason}"
            ) from exc

        except Exception:
            temporary.unlink(missing_ok=True)
            raise

    # ---------------------------------------------------------
    # USER AUTHENTICATION
    # ---------------------------------------------------------

    def login(self, email, password):
        result = self._request(
            "POST",
            "/api/v1/auth/login",
            data={
                "email": email.strip(),
                "password": password,
            },
        )

        token = result.get("access_token")

        if not token:
            raise HSECloudError(
                "Login response did not contain an access token."
            )

        self.access_token = token
        return result

    def get_current_user(self):
        return self._request(
            "GET",
            "/api/v1/auth/me",
            headers=self._authorization_headers(),
        )

    # ---------------------------------------------------------
    # COMPANY SITES
    # ---------------------------------------------------------

    def get_company_sites(self, company_id):
        company_id = urllib.parse.quote(str(company_id), safe="")

        return self._request(
            "GET",
            f"/api/v1/companies/{company_id}/sites",
            headers=self._authorization_headers(),
        )

    # ---------------------------------------------------------
    # DEVICE REGISTRATION AND SECURITY
    # ---------------------------------------------------------

    def register_device(self, site_id, device_name):
        device_uid = str(uuid.uuid4())

        result = self._request(
            "POST",
            "/api/v1/devices/register",
            data={
                "device_uid": device_uid,
                "site_id": str(site_id),
                "device_name": str(device_name).strip(),
            },
            headers=self._authorization_headers(),
        )

        credential = result.get("device_credential")

        if not credential:
            raise HSECloudError(
                "Device registration did not return a device credential."
            )

        save_device_credential(device_uid, credential)
        return result

    def authenticate_device(self, device_uid):
        credential = get_device_credential(device_uid)

        if not credential:
            raise HSECloudError(
                "No saved credential was found for this device."
            )

        return self._request(
            "POST",
            "/api/v1/devices/authenticate",
            headers={
                **self._authorization_headers(),
                "X-Device-UID": str(device_uid),
                "X-Device-Credential": credential,
            },
        )

    def heartbeat(self, device_uid):
        credential = get_device_credential(device_uid)

        if not credential:
            raise HSECloudError(
                "No saved credential was found for this device."
            )

        return self._request(
            "POST",
            "/api/v1/devices/heartbeat",
            headers={
                **self._authorization_headers(),
                "X-Device-UID": str(device_uid),
                "X-Device-Credential": credential,
            },
        )

    # ---------------------------------------------------------
    # OBSERVATION RECORDS
    # ---------------------------------------------------------

    def upload_observation(
        self,
        site_id,
        observation_number,
        payload,
    ):
        """Create or update by company, site and observation number."""

        return self._request(
            "POST",
            "/api/v1/observations",
            data={
                "site_id": str(site_id),
                "observation_number": str(observation_number),
                "payload": payload,
            },
            headers=self._authorization_headers(),
        )

    def list_observations(self, site_id=None):
        endpoint = "/api/v1/observations"

        if site_id:
            endpoint += "?" + urllib.parse.urlencode({
                "site_id": str(site_id)
            })

        return self._request(
            "GET",
            endpoint,
            headers=self._authorization_headers(),
        )

    def get_observation(self, observation_id):
        observation_id = urllib.parse.quote(
            str(observation_id), safe=""
        )

        return self._request(
            "GET",
            f"/api/v1/observations/{observation_id}",
            headers=self._authorization_headers(),
        )

    def update_observation(self, observation_id, payload):
        observation_id = urllib.parse.quote(
            str(observation_id), safe=""
        )

        return self._request(
            "PUT",
            f"/api/v1/observations/{observation_id}",
            data={"payload": payload},
            headers=self._authorization_headers(),
        )

    # ---------------------------------------------------------
    # DIRECT OBSERVATION ATTACHMENTS
    # ---------------------------------------------------------

    def upload_observation_attachment(
        self,
        observation_id,
        file_path,
    ):
        observation_id = urllib.parse.quote(
            str(observation_id), safe=""
        )

        return self._request_file(
            f"/api/v1/observations/{observation_id}/attachments",
            file_path,
        )

    def list_observation_attachments(self, observation_id):
        observation_id = urllib.parse.quote(
            str(observation_id), safe=""
        )

        return self._request(
            "GET",
            f"/api/v1/observations/{observation_id}/attachments",
            headers=self._authorization_headers(),
        )

    # ---------------------------------------------------------
    # OBSERVATION CLOSE-OUT
    # ---------------------------------------------------------

    def create_closeout(self, observation_id, source_batch_id):
        observation_id = urllib.parse.quote(
            str(observation_id), safe=""
        )

        batch_id = str(source_batch_id).strip()
        if not batch_id:
            raise ValueError("Closeout source batch ID cannot be blank.")
        if len(batch_id) > 200:
            raise ValueError(
                "Closeout source batch ID cannot exceed 200 characters."
            )

        return self._request(
            "POST",
            f"/api/v1/observations/{observation_id}/closeout",
            headers={
                **self._authorization_headers(),
                "Idempotency-Key": batch_id,
            },
        )

    def list_closeouts(self, observation_id):
        observation_id = urllib.parse.quote(
            str(observation_id), safe=""
        )

        return self._request(
            "GET",
            f"/api/v1/observations/{observation_id}/closeouts",
            headers=self._authorization_headers(),
        )

    # ---------------------------------------------------------
    # CLOSE-OUT EVIDENCE
    # ---------------------------------------------------------

    def upload_evidence(self, closeout_id, file_path):
        closeout_id = urllib.parse.quote(
            str(closeout_id), safe=""
        )

        return self._request_file(
            f"/api/v1/observations/closeouts/"
            f"{closeout_id}/attachments",
            file_path,
        )

    def list_evidence(self, closeout_id):
        closeout_id = urllib.parse.quote(
            str(closeout_id), safe=""
        )

        return self._request(
            "GET",
            f"/api/v1/observations/closeouts/"
            f"{closeout_id}/attachments",
            headers=self._authorization_headers(),
        )

    def download_evidence(self, attachment_id, destination):
        attachment_id = urllib.parse.quote(
            str(attachment_id), safe=""
        )

        return self._request_download(
            f"/api/v1/observations/attachments/"
            f"{attachment_id}/download",
            destination,
        )

    def download_observation_attachment(
        self,
        attachment_id,
        destination,
    ):
        return self.download_evidence(
            attachment_id,
            destination,
        )

    # ---------------------------------------------------------
    # CLOSE-OUT SUBMISSION AND REVIEW
    # ---------------------------------------------------------

    def submit_closeout(self, closeout_id):
        closeout_id = urllib.parse.quote(
            str(closeout_id), safe=""
        )

        return self._request(
            "POST",
            f"/api/v1/observations/closeouts/"
            f"{closeout_id}/submit",
            headers=self._authorization_headers(),
        )

    def review_closeout(
        self,
        closeout_id,
        decision,
        comments=None,
    ):
        closeout_id = urllib.parse.quote(
            str(closeout_id), safe=""
        )

        return self._request(
            "POST",
            f"/api/v1/observations/closeouts/"
            f"{closeout_id}/review",
            data={
                "decision": str(decision),
                "comments": comments,
            },
            headers=self._authorization_headers(),
        )

    # ---------------------------------------------------------
    # CAPA RECORDS
    # ---------------------------------------------------------

    def upload_capa(
        self,
        site_id,
        source_local_id,
        capa_number,
        payload,
        cloud_observation_id=None,
    ):
        """Create or update a CAPA using its stable local source ID."""

        local_id = str(source_local_id).strip()
        number = str(capa_number).strip()

        if not local_id:
            raise ValueError("CAPA source local ID cannot be blank.")
        if not number:
            raise ValueError("CAPA number cannot be blank.")

        data = {
            "site_id": str(site_id),
            "source_local_id": local_id,
            "capa_number": number,
            "payload": payload if isinstance(payload, dict) else {},
        }

        if cloud_observation_id:
            data["cloud_observation_id"] = str(cloud_observation_id)

        return self._request(
            "POST",
            "/api/v1/capas",
            data=data,
            headers=self._authorization_headers(),
        )

    def list_capas(self, site_id=None):
        endpoint = "/api/v1/capas"

        if site_id:
            endpoint += "?" + urllib.parse.urlencode({
                "site_id": str(site_id)
            })

        return self._request(
            "GET",
            endpoint,
            headers=self._authorization_headers(),
        )

    def get_capa(self, capa_id):
        capa_id = urllib.parse.quote(str(capa_id), safe="")

        return self._request(
            "GET",
            f"/api/v1/capas/{capa_id}",
            headers=self._authorization_headers(),
        )

    def update_capa(
        self,
        capa_id,
        payload,
        cloud_observation_id=None,
    ):
        capa_id = urllib.parse.quote(str(capa_id), safe="")
        data = {
            "payload": payload if isinstance(payload, dict) else {},
        }

        if cloud_observation_id:
            data["cloud_observation_id"] = str(cloud_observation_id)

        return self._request(
            "PUT",
            f"/api/v1/capas/{capa_id}",
            data=data,
            headers=self._authorization_headers(),
        )

    # ---------------------------------------------------------
    # CAPA ATTACHMENTS / EVIDENCE
    # ---------------------------------------------------------

    def upload_capa_attachment(
        self,
        capa_id,
        file_path,
        source_local_attachment_id,
        attachment_type="Evidence",
    ):
        """
        Upload a local CAPA attachment.

        The stable local attachment ID is sent as the idempotency key.
        Retrying the same upload will not create a duplicate cloud record.
        """

        capa_id = urllib.parse.quote(str(capa_id), safe="")
        local_attachment_id = str(
            source_local_attachment_id
        ).strip()

        if not local_attachment_id:
            raise ValueError(
                "CAPA attachment local ID cannot be blank."
            )

        if len(local_attachment_id) > 200:
            raise ValueError(
                "CAPA attachment local ID cannot exceed 200 characters."
            )

        attachment_type = str(
            attachment_type or "Evidence"
        ).strip() or "Evidence"

        if len(attachment_type) > 150:
            raise ValueError(
                "CAPA attachment type cannot exceed 150 characters."
            )

        return self._request_file(
            f"/api/v1/capas/{capa_id}/attachments",
            file_path,
            extra_headers={
                "Idempotency-Key": local_attachment_id,
                "X-Attachment-Type": attachment_type,
            },
        )

    def list_capa_attachments(self, capa_id):
        """List attachments belonging to a cloud CAPA."""

        capa_id = urllib.parse.quote(str(capa_id), safe="")

        return self._request(
            "GET",
            f"/api/v1/capas/{capa_id}/attachments",
            headers=self._authorization_headers(),
        )

    def download_capa_attachment(
        self,
        attachment_id,
        destination,
    ):
        """Download a CAPA attachment from cloud storage."""

        attachment_id = urllib.parse.quote(
            str(attachment_id), safe=""
        )

        return self._request_download(
            f"/api/v1/capas/attachments/"
            f"{attachment_id}/download",
            destination,
        )