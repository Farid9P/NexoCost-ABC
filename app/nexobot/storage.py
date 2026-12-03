from contextlib import contextmanager
import sqlite3


@contextmanager
def connection(path, **kwargs):
    c=sqlite3.connect(path,timeout=15,**kwargs)
    c.row_factory=sqlite3.Row
    try:
        yield c
        c.commit()
    except Exception:
        c.rollback()
        raise
    finally:c.close()
