import ctypes
import socket

from .errors import ServiceError

ALLOW = 0x7FFF0000
DENY_WITH_EPERM = 0x00050001
COMPARE_EQUAL = 4


class ArgumentComparison(ctypes.Structure):
    _fields_ = [
        ("argument", ctypes.c_uint),
        ("operator", ctypes.c_uint),
        ("first", ctypes.c_uint64),
        ("second", ctypes.c_uint64),
    ]


def restrict_network() -> None:
    """Install a Linux policy inherited by LibreOffice and other job children."""
    try:
        library = ctypes.CDLL("libseccomp.so.2")
    except OSError as exc:
        raise ServiceError("SERVICE_UNAVAILABLE") from exc

    library.seccomp_init.argtypes = [ctypes.c_uint32]
    library.seccomp_init.restype = ctypes.c_void_p
    library.seccomp_release.argtypes = [ctypes.c_void_p]
    library.seccomp_syscall_resolve_name.argtypes = [ctypes.c_char_p]
    library.seccomp_rule_add_array.argtypes = [
        ctypes.c_void_p,
        ctypes.c_uint32,
        ctypes.c_int,
        ctypes.c_uint,
        ctypes.POINTER(ArgumentComparison),
    ]
    library.seccomp_load.argtypes = [ctypes.c_void_p]
    context = library.seccomp_init(ALLOW)
    if not context:
        raise ServiceError("SERVICE_UNAVAILABLE")
    try:
        # The worker inherits no network descriptors. Denying socket domains and io_uring
        # leaves the UNIX sockets used by the LibreOffice process available.
        for name in (b"socket", b"socketpair"):
            syscall = library.seccomp_syscall_resolve_name(name)
            for family_name in ("AF_INET", "AF_INET6", "AF_PACKET", "AF_VSOCK", "AF_XDP"):
                family = getattr(socket, family_name, None)
                if not isinstance(family, int):
                    continue
                argument = ArgumentComparison(0, COMPARE_EQUAL, family, 0)
                if library.seccomp_rule_add_array(
                    context, DENY_WITH_EPERM, syscall, 1, ctypes.byref(argument)
                ):
                    raise ServiceError("SERVICE_UNAVAILABLE")
        io_uring = library.seccomp_syscall_resolve_name(b"io_uring_setup")
        if io_uring >= 0 and library.seccomp_rule_add_array(context, DENY_WITH_EPERM, io_uring, 0, None):
            raise ServiceError("SERVICE_UNAVAILABLE")
        if library.seccomp_load(context):
            raise ServiceError("SERVICE_UNAVAILABLE")
    finally:
        library.seccomp_release(context)
