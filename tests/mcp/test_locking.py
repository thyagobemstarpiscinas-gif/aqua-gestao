import multiprocessing
import pytest
from integrations.acqua_mcp.locking import FileLock


def _take_lock(path, ready):
    with FileLock(path).hold():
        ready.set()


def test_lock_serializa_processos_no_mesmo_disco(tmp_path):
    ready = multiprocessing.Event()
    lock = FileLock(str(tmp_path / 'writer.lock'))
    with lock.hold():
        process = multiprocessing.Process(target=_take_lock, args=(str(lock.path), ready))
        process.start()
        try:
            assert not ready.wait(0.15)
        finally:
            pass
    assert ready.wait(3)
    process.join(timeout=3)
    assert process.exitcode == 0


def test_lock_exige_caminho_absoluto():
    with pytest.raises(ValueError):
        FileLock('writer.lock')
