"""
db.py  -  Foydalanuvchilarni Telegram ID bo'yicha eslab qoladi (SQLite, fayl: bot.db).
Tarix tozalansa yoki bot o'chirib qayta ishga tushirilsa ham ID o'zgarmaydi,
shuning uchun bot foydalanuvchini taniydi.
"""
import os
import sqlite3
import time

DB_PATH = os.getenv("DB_PATH", "bot.db")
_conn = sqlite3.connect(DB_PATH, check_same_thread=False, isolation_level=None)
_conn.row_factory = sqlite3.Row
_conn.execute("PRAGMA journal_mode=WAL")      # bir vaqtda o'qish/yozish xavfsizroq, qulflanib qolmaydi
_conn.execute("PRAGMA busy_timeout=5000")
_conn.execute("PRAGMA synchronous=NORMAL")
try:
    os.chmod(DB_PATH, 0o600)                  # faqat egasi o'qiy olsin (Linux/macOS; Windowsda e'tiborsiz)
except OSError:
    pass
_conn.executescript(
    """
CREATE TABLE IF NOT EXISTS users(
    user_id       INTEGER PRIMARY KEY,
    username      TEXT,
    first_name    TEXT,
    free_used     INTEGER DEFAULT 0,   -- bepul taqdimot ishlatildimi
    credits       INTEGER DEFAULT 0,   -- sotib olingan, hali ishlatilmagan taqdimotlar
    total_made    INTEGER DEFAULT 0,
    pending_topic TEXT,                -- to'lov kutilayotgan mavzu
    pending_n     INTEGER,
    created_at    INTEGER
);
CREATE TABLE IF NOT EXISTS payments(
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id    INTEGER,
    status     TEXT DEFAULT 'pending',   -- pending / approved / rejected
    qty        INTEGER DEFAULT 0,
    amount     INTEGER DEFAULT 0,
    created_at INTEGER,
    decided_at INTEGER
);
CREATE TABLE IF NOT EXISTS orders(
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id    INTEGER,
    topic      TEXT,
    slides     INTEGER,
    kind       TEXT,                     -- free / credit / admin
    created_at INTEGER
);
"""
)


# eski bazaga yangi ustunlar qo'shish (bor bo'lsa, o'tkazib yuboriladi)
_MIGRATE = {
    "users": ["last_name TEXT", "author_name TEXT", "draft_topic TEXT", "draft_msg INTEGER",
              "banned INTEGER DEFAULT 0", "pending_msg INTEGER"],
    "payments": ["file_id TEXT", "file_unique_id TEXT", "ftype TEXT", "topic TEXT",
                 "slides INTEGER", "decided_by INTEGER"],
}
for _tbl, _cols in _MIGRATE.items():
    for _col in _cols:
        try:
            _conn.execute(f"ALTER TABLE {_tbl} ADD COLUMN {_col}")
        except sqlite3.OperationalError:
            pass

_conn.executescript(
    """
CREATE TABLE IF NOT EXISTS admins(
    user_id    INTEGER PRIMARY KEY,
    added_by   INTEGER,
    created_at INTEGER
);
CREATE TABLE IF NOT EXISTS audit(
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    admin_id   INTEGER,
    action     TEXT,
    target     INTEGER,
    detail     TEXT,
    created_at INTEGER
);
CREATE INDEX IF NOT EXISTS idx_pay_user   ON payments(user_id, status);
CREATE INDEX IF NOT EXISTS idx_pay_unique ON payments(file_unique_id);
CREATE INDEX IF NOT EXISTS idx_orders_user ON orders(user_id);
"""
)


def upsert_user(uid: int, username: str | None, first_name: str | None, last_name: str | None = None):
    _conn.execute(
        "INSERT INTO users(user_id, username, first_name, last_name, created_at) VALUES(?,?,?,?,?) "
        "ON CONFLICT(user_id) DO UPDATE SET username=excluded.username, "
        "first_name=excluded.first_name, last_name=excluded.last_name",
        (uid, username, first_name, last_name, int(time.time())),
    )


def set_author(uid: int, name: str):
    _conn.execute("UPDATE users SET author_name=? WHERE user_id=?", (name, uid))


def author_for(uid: int) -> str:
    """Muqovada chiqadigan ism: /ism bilan kiritilgan, bo'lmasa Telegram ism-familiyasi."""
    u = get_user(uid)
    if not u:
        return ""
    if u["author_name"]:
        return u["author_name"]
    full = f"{u['first_name'] or ''} {u['last_name'] or ''}".strip()
    return full or (f"@{u['username']}" if u["username"] else "")


def get_user(uid: int):
    return _conn.execute("SELECT * FROM users WHERE user_id=?", (uid,)).fetchone()


def claim(uid: int, is_admin: bool = False, allow_free: bool = True):
    """Taqdimot yasash huquqini oladi: 'free' | 'credit' | 'admin' | None (to'lov kerak).
    allow_free=False bo'lsa (kunlik bepul limit tugagan), bepul huquq ishlatilmaydi."""
    if is_admin:
        return "admin"
    if allow_free and _conn.execute("UPDATE users SET free_used=1 WHERE user_id=? AND free_used=0", (uid,)).rowcount:
        return "free"
    if _conn.execute("UPDATE users SET credits=credits-1 WHERE user_id=? AND credits>0", (uid,)).rowcount:
        return "credit"
    return None


def refund(uid: int, kind: str):
    """Xatolik bo'lsa, olingan huquqni qaytaradi."""
    if kind == "free":
        _conn.execute("UPDATE users SET free_used=0 WHERE user_id=?", (uid,))
    elif kind == "credit":
        _conn.execute("UPDATE users SET credits=credits+1 WHERE user_id=?", (uid,))


def record_order(uid: int, topic: str, n: int, kind: str):
    _conn.execute(
        "INSERT INTO orders(user_id, topic, slides, kind, created_at) VALUES(?,?,?,?,?)",
        (uid, topic, n, kind, int(time.time())),
    )
    _conn.execute("UPDATE users SET total_made=total_made+1 WHERE user_id=?", (uid,))


def set_pending(uid: int, topic: str, n: int, msg_id: int | None = None):
    _conn.execute("UPDATE users SET pending_topic=?, pending_n=?, pending_msg=? WHERE user_id=?",
                  (topic, n, msg_id, uid))


def get_pending_msg(uid: int):
    r = _conn.execute("SELECT pending_msg FROM users WHERE user_id=?", (uid,)).fetchone()
    return r[0] if r else None


def get_pending(uid: int):
    r = _conn.execute("SELECT pending_topic, pending_n FROM users WHERE user_id=?", (uid,)).fetchone()
    if r and r["pending_topic"]:
        return r["pending_topic"], r["pending_n"]
    return None


def clear_pending(uid: int):
    _conn.execute("UPDATE users SET pending_topic=NULL, pending_n=NULL, pending_msg=NULL WHERE user_id=?", (uid,))


def add_credits(uid: int, n: int):
    _conn.execute("UPDATE users SET credits=MAX(0, credits+?) WHERE user_id=?", (n, uid))


# ---- mavzu qoralamasi (slayd soni tanlanguncha; bot qayta ishga tushsa ham saqlanadi) ----
def set_draft(uid: int, topic: str, msg_id: int):
    _conn.execute("UPDATE users SET draft_topic=?, draft_msg=? WHERE user_id=?", (topic, msg_id, uid))


def get_draft(uid: int):
    r = _conn.execute("SELECT draft_topic, draft_msg FROM users WHERE user_id=?", (uid,)).fetchone()
    if r and r["draft_topic"]:
        return r["draft_topic"], r["draft_msg"]
    return None


def clear_draft(uid: int):
    _conn.execute("UPDATE users SET draft_topic=NULL, draft_msg=NULL WHERE user_id=?", (uid,))


# ---- to'lovlar ----
def has_pending_payment(uid: int) -> bool:
    return _conn.execute(
        "SELECT 1 FROM payments WHERE user_id=? AND status='pending'", (uid,)
    ).fetchone() is not None


def receipt_used(unique_id: str) -> bool:
    """Shu chek rasmi avval yuborilib, kutilayotgan yoki tasdiqlangan bo'lsa True (qayta ishlatishdan himoya)."""
    return _conn.execute(
        "SELECT 1 FROM payments WHERE file_unique_id=? AND status IN ('pending','approved')", (unique_id,)
    ).fetchone() is not None


def recent_payments_count(uid: int, seconds: int = 86400) -> int:
    return _conn.execute(
        "SELECT COUNT(*) FROM payments WHERE user_id=? AND created_at>?", (uid, int(time.time()) - seconds)
    ).fetchone()[0]


def create_payment(uid: int, file_id=None, unique_id=None, ftype=None, topic=None, slides=None) -> int:
    cur = _conn.execute(
        "INSERT INTO payments(user_id, created_at, file_id, file_unique_id, ftype, topic, slides) "
        "VALUES(?,?,?,?,?,?,?)",
        (uid, int(time.time()), file_id, unique_id, ftype, topic, slides),
    )
    return cur.lastrowid


def get_payment(pid: int):
    return _conn.execute("SELECT * FROM payments WHERE id=?", (pid,)).fetchone()


def decide_payment(pid: int, status: str, qty: int = 0, amount: int = 0, by: int | None = None,
                   allowed: tuple = ("pending",)):
    """Holatni faqat 'allowed' holatlardan o'zgartiradi (ikki marta bosilsa, ikkinchisi None qaytaradi)."""
    marks = ",".join("?" * len(allowed))
    cur = _conn.execute(
        f"UPDATE payments SET status=?, qty=?, amount=?, decided_at=?, decided_by=? "
        f"WHERE id=? AND status IN ({marks})",
        (status, qty, amount, int(time.time()), by, pid, *allowed),
    )
    if not cur.rowcount:
        return None
    return get_payment(pid)


def _tx(fn):
    """Bir nechta amalni bitta tranzaksiyada bajaradi: yo hammasi, yo hech narsa (uzilib qolsa pul yo'qolmaydi)."""
    _conn.execute("BEGIN IMMEDIATE")
    try:
        res = fn()
        _conn.execute("COMMIT")
        return res
    except BaseException:
        _conn.execute("ROLLBACK")
        raise


def approve_payment(pid: int, qty: int, amount: int, by: int, allowed: tuple = ("pending", "rejected")):
    """Chekni tasdiqlaydi VA kreditni qo'shadi - bitta tranzaksiyada. Allaqachon hal qilingan bo'lsa None."""
    def work():
        marks = ",".join("?" * len(allowed))
        cur = _conn.execute(
            f"UPDATE payments SET status='approved', qty=?, amount=?, decided_at=?, decided_by=? "
            f"WHERE id=? AND status IN ({marks})", (qty, amount, int(time.time()), by, pid, *allowed))
        if not cur.rowcount:
            return None
        p = get_payment(pid)
        _conn.execute("UPDATE users SET credits=credits+? WHERE user_id=?", (qty, p["user_id"]))
        return p
    return _tx(work)


def revoke_payment(pid: int, by: int):
    """Tasdiqni bekor qiladi VA kreditni (0 dan pastga tushirmay) ayiradi - bitta tranzaksiyada."""
    def work():
        cur = _conn.execute(
            "UPDATE payments SET status='revoked', decided_at=?, decided_by=? WHERE id=? AND status='approved'",
            (int(time.time()), by, pid))
        if not cur.rowcount:
            return None
        p = get_payment(pid)
        _conn.execute("UPDATE users SET credits=MAX(0, credits-?) WHERE user_id=?", (p["qty"] or 0, p["user_id"]))
        return p
    return _tx(work)


def payments_by_status(statuses: tuple, limit: int = 10):
    marks = ",".join("?" * len(statuses))
    return _conn.execute(
        f"SELECT * FROM payments WHERE status IN ({marks}) ORDER BY id DESC LIMIT ?", (*statuses, limit)
    ).fetchall()


def recent_payments(limit: int = 10):
    return _conn.execute("SELECT * FROM payments ORDER BY id DESC LIMIT ?", (limit,)).fetchall()


# ---- bloklash, jurnal, limitlar ----
def set_banned(uid: int, flag: bool):
    _conn.execute("UPDATE users SET banned=? WHERE user_id=?", (1 if flag else 0, uid))


def is_banned(uid: int) -> bool:
    r = _conn.execute("SELECT banned FROM users WHERE user_id=?", (uid,)).fetchone()
    return bool(r and r[0])


def audit(admin_id: int, action: str, target: int | None = None, detail: str = ""):
    """Admin harakatlari jurnali (kim, nima qildi) - javobgarlik va tekshiruv uchun."""
    _conn.execute("INSERT INTO audit(admin_id, action, target, detail, created_at) VALUES(?,?,?,?,?)",
                  (admin_id, action, target, (detail or "")[:200], int(time.time())))


def recent_audit(limit: int = 20):
    return _conn.execute("SELECT * FROM audit ORDER BY id DESC LIMIT ?", (limit,)).fetchall()


def orders_since(uid: int, seconds: int = 86400) -> int:
    return _conn.execute("SELECT COUNT(*) FROM orders WHERE user_id=? AND created_at>?",
                         (uid, int(time.time()) - seconds)).fetchone()[0]


def free_orders_since(seconds: int = 86400) -> int:
    return _conn.execute("SELECT COUNT(*) FROM orders WHERE kind='free' AND created_at>?",
                         (int(time.time()) - seconds,)).fetchone()[0]


# ---- adminlar (bazada saqlanadi) ----
def add_admin(uid: int, by: int = 0):
    _conn.execute("INSERT OR IGNORE INTO admins(user_id, added_by, created_at) VALUES(?,?,?)",
                  (uid, by, int(time.time())))


def del_admin(uid: int) -> bool:
    return _conn.execute("DELETE FROM admins WHERE user_id=?", (uid,)).rowcount > 0


def admin_ids_db() -> set[int]:
    return {r[0] for r in _conn.execute("SELECT user_id FROM admins")}


# ---- admin ma'lumotlari ----
def stats() -> dict:
    q = lambda sql: _conn.execute(sql).fetchone()[0]  # noqa: E731
    return {
        "users": q("SELECT COUNT(*) FROM users"),
        "free_used": q("SELECT COUNT(*) FROM users WHERE free_used=1"),
        "orders": q("SELECT COUNT(*) FROM orders"),
        "paid_orders": q("SELECT COUNT(*) FROM orders WHERE kind='credit'"),
        "admin_orders": q("SELECT COUNT(*) FROM orders WHERE kind='admin'"),
        "revenue": q("SELECT COALESCE(SUM(amount),0) FROM payments WHERE status='approved'"),
        "pending": q("SELECT COUNT(*) FROM payments WHERE status='pending'"),
        "rejected": q("SELECT COUNT(*) FROM payments WHERE status='rejected'"),
    }


def count_users() -> int:
    return _conn.execute("SELECT COUNT(*) FROM users").fetchone()[0]


def list_users(offset: int = 0, limit: int = 15):
    return _conn.execute(
        "SELECT user_id, first_name, username, total_made, credits FROM users "
        "ORDER BY total_made DESC, created_at DESC LIMIT ? OFFSET ?", (limit, offset)
    ).fetchall()


def recent_orders(limit: int = 20):
    return _conn.execute("SELECT * FROM orders ORDER BY id DESC LIMIT ?", (limit,)).fetchall()


def user_orders(uid: int, limit: int = 10):
    return _conn.execute("SELECT * FROM orders WHERE user_id=? ORDER BY id DESC LIMIT ?", (uid, limit)).fetchall()


def all_user_ids() -> list[int]:
    return [r[0] for r in _conn.execute("SELECT user_id FROM users")]
