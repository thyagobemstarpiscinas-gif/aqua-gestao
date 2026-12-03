"""Lock entre processos. O caminho deve estar em disco persistente da única réplica."""
import fcntl
from contextlib import contextmanager
from pathlib import Path


class FileLock:
    def __init__(self, path):
        self.path = Path(path)
        if not self.path.is_absolute():
            raise ValueError('Lock de escrita exige caminho absoluto em disco persistente.')

    @contextmanager
    def hold(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.path.open('a') as handle:
            fcntl.flock(handle, fcntl.LOCK_EX)
            try:
                yield
            finally:
                fcntl.flock(handle, fcntl.LOCK_UN)
