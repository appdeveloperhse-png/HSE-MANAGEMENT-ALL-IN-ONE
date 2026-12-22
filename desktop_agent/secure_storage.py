import ctypes
from ctypes import wintypes


# Windows Credential Manager functions.
CRED_TYPE_GENERIC = 1
CRED_PERSIST_LOCAL_MACHINE = 2


class FILETIME(ctypes.Structure):
    _fields_ = [
        ("dwLowDateTime", wintypes.DWORD),
        ("dwHighDateTime", wintypes.DWORD),
    ]


class CREDENTIAL_ATTRIBUTEW(ctypes.Structure):
    _fields_ = [
        ("Keyword", wintypes.LPWSTR),
        ("Flags", wintypes.DWORD),
        ("ValueSize", wintypes.DWORD),
        ("Value", ctypes.POINTER(ctypes.c_ubyte)),
    ]


class CREDENTIALW(ctypes.Structure):
    _fields_ = [
        ("Flags", wintypes.DWORD),
        ("Type", wintypes.DWORD),
        ("TargetName", wintypes.LPWSTR),
        ("Comment", wintypes.LPWSTR),
        ("LastWritten", FILETIME),
        ("CredentialBlobSize", wintypes.DWORD),
        ("CredentialBlob", ctypes.POINTER(ctypes.c_ubyte)),
        ("Persist", wintypes.DWORD),
        ("AttributeCount", wintypes.DWORD),
        ("Attributes", ctypes.POINTER(CREDENTIAL_ATTRIBUTEW)),
        ("TargetAlias", wintypes.LPWSTR),
        ("UserName", wintypes.LPWSTR),
    ]


_advapi32 = ctypes.WinDLL("Advapi32.dll", use_last_error=True)

_CredWriteW = _advapi32.CredWriteW
_CredWriteW.argtypes = [
    ctypes.POINTER(CREDENTIALW),
    wintypes.DWORD,
]
_CredWriteW.restype = wintypes.BOOL

_CredReadW = _advapi32.CredReadW
_CredReadW.argtypes = [
    wintypes.LPCWSTR,
    wintypes.DWORD,
    wintypes.DWORD,
    ctypes.POINTER(ctypes.POINTER(CREDENTIALW)),
]
_CredReadW.restype = wintypes.BOOL

_CredFree = _advapi32.CredFree
_CredFree.argtypes = [ctypes.c_void_p]
_CredFree.restype = None


def _target_name(device_uid):
    return f"HSECloud:DeviceCredential:{device_uid}"


def save_device_credential(device_uid, credential):
    """Save a device credential securely in Windows Credential Manager."""

    if not device_uid or not credential:
        raise ValueError("Device UID and credential are required.")

    credential_bytes = credential.encode("utf-8")
    credential_buffer = (ctypes.c_ubyte * len(credential_bytes))(
        *credential_bytes
    )

    item = CREDENTIALW()
    item.Flags = 0
    item.Type = CRED_TYPE_GENERIC
    item.TargetName = _target_name(device_uid)
    item.Comment = "HSE Cloud desktop device credential"
    item.CredentialBlobSize = len(credential_bytes)
    item.CredentialBlob = ctypes.cast(
        credential_buffer,
        ctypes.POINTER(ctypes.c_ubyte),
    )
    item.Persist = CRED_PERSIST_LOCAL_MACHINE
    item.AttributeCount = 0
    item.Attributes = None
    item.TargetAlias = None
    item.UserName = str(device_uid)

    if not _CredWriteW(ctypes.byref(item), 0):
        error_code = ctypes.get_last_error()
        raise OSError(
            error_code,
            "Could not save the device credential in Windows Credential Manager.",
        )


def get_device_credential(device_uid):
    """Retrieve a saved device credential from Windows Credential Manager."""

    if not device_uid:
        return None

    result = ctypes.POINTER(CREDENTIALW)()

    success = _CredReadW(
        _target_name(device_uid),
        CRED_TYPE_GENERIC,
        0,
        ctypes.byref(result),
    )

    if not success:
        error_code = ctypes.get_last_error()

        # ERROR_NOT_FOUND: no credential saved for this device.
        if error_code == 1168:
            return None

        raise OSError(
            error_code,
            "Could not retrieve the device credential from Windows Credential Manager.",
        )

    try:
        item = result.contents

        credential_bytes = ctypes.string_at(
            item.CredentialBlob,
            item.CredentialBlobSize,
        )

        return credential_bytes.decode("utf-8")

    finally:
        _CredFree(result)


def delete_device_credential(device_uid):
    """Delete a saved device credential from Windows Credential Manager."""

    if not device_uid:
        return

    delete_function = _advapi32.CredDeleteW
    delete_function.argtypes = [
        wintypes.LPCWSTR,
        wintypes.DWORD,
        wintypes.DWORD,
    ]
    delete_function.restype = wintypes.BOOL

    if not delete_function(
        _target_name(device_uid),
        CRED_TYPE_GENERIC,
        0,
    ):
        error_code = ctypes.get_last_error()

        if error_code != 1168:
            raise OSError(
                error_code,
                "Could not delete the device credential.",
            )