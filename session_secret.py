"""A process-local credential holder; never serialize it."""


class SessionSecret:
    def __init__(self):
        self._buffer = bytearray()

    @property
    def present(self):
        return bool(self._buffer)

    def replace(self, value):
        self.clear()
        self._buffer = bytearray(value.encode('utf-8'))

    def reveal_for_worker(self):
        return self._buffer.decode('utf-8')

    def redact(self, text):
        return text.replace(self.reveal_for_worker(), '[REDACTED]') if self.present else text

    def clear(self):
        # Best effort: Python/OS may retain other transient copies until process exit.
        self._buffer[:] = b'\x00' * len(self._buffer)
        self._buffer.clear()

    def __repr__(self):
        return '<SessionSecret>'

    def __getstate__(self):
        raise TypeError('Session credentials cannot be serialized')
