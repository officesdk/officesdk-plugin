"""Check kernel enforcement without sending a packet (UDP connect has no payload)."""
import errno
import socket

def guarded():
    for family, target in ((socket.AF_INET, "192.0.2.1"), (socket.AF_INET6, "2001:db8::1")):
        try:
            with socket.socket(family, socket.SOCK_DGRAM) as sock:
                if sock.connect_ex((target, 9)) not in (errno.EACCES, errno.EPERM, getattr(errno, "WSAEACCES", 10013)):
                    return False
        except OSError:
            return False
    return True



def ordinary_plugin_enabled():
    from pathlib import Path
    import sys
    marker = Path(__file__).resolve().parent / ".ordinary-native-plugin"
    return sys.platform == "darwin" and marker.is_file() and not guarded()
