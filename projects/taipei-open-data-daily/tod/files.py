"""File helpers for a synced folder: short locks by OneDrive or a scanner are retried."""
import contextlib, json, msvcrt, shutil, time


def retry(f, tries=10, wait=.5):
    for n in range(tries):
        try: return f()
        except PermissionError:
            if n + 1 == tries: raise
            time.sleep(wait)


def write(path, text):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + '.tmp')
    retry(lambda: tmp.write_text(text, encoding='utf-8')); retry(lambda: tmp.replace(path))


def dump(path, obj):
    write(path, json.dumps(obj, ensure_ascii=False, indent=1, default=float))


def copy(src, dst):
    if not dst.exists() or dst.stat().st_size != src.stat().st_size or (src.stat().st_size < 1e6 and dst.read_bytes() != src.read_bytes()):
        dst.parent.mkdir(parents=True, exist_ok=True); retry(lambda: shutil.copyfile(src, dst))


class Busy(Exception):
    pass


@contextlib.contextmanager
def lock(path, wait=90):
    """One run at a time. Windows drops the lock if the process dies."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, 'a+b') as f:
        end = time.monotonic() + wait
        while True:
            try: f.seek(0); msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1); break
            except OSError:
                if time.monotonic() > end: raise Busy
                time.sleep(1)
        try: yield
        finally: f.seek(0); msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
