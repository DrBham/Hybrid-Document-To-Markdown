"""Blocks network access from Python in a worker process. It is not a sandbox of the operating system."""
import sys

_NETWORK_EVENTS = {
    "socket.connect", "socket.bind", "socket.sendto", "socket.getaddrinfo", "socket.gethostbyname",
    "socket.gethostbyaddr", "socket.getnameinfo",
}


class NetworkAccessBlocked(PermissionError):
    """A parser tried to reach the network."""


def install_network_guard():
    """Permanently deny Python socket networking in this process only.

    Install before importing parsers. Audit hooks also cover references to socket
    functions retained by dependencies. Native-library networking is not covered.
    Returns a list that gets the name of every blocked event.
    """
    blocked_events = []

    def block_network_events(event, _arguments):
        if event in _NETWORK_EVENTS:
            blocked_events.append(event)  # never the address or data of the document
            raise NetworkAccessBlocked("Network access is disabled during local conversion")

    sys.addaudithook(block_network_events)
    return blocked_events
