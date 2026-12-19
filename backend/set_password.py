"""Set a user's password from the server:  python3 set_password.py someone@example.com"""
import sys, getpass
try:
    from dotenv import load_dotenv; load_dotenv()
except ImportError:
    pass
from database import get_db, hash_pw
from auth import end_other_sessions

if len(sys.argv) != 2:
    sys.exit(__doc__)
a = getpass.getpass("New password (8+ characters, nothing shows while typing): ")
if len(a) < 8 or a != getpass.getpass("Repeat it: "):
    sys.exit("Not changed: too short, or the two did not match.")
conn = get_db(); c = conn.cursor()
c.execute("SELECT id FROM users WHERE email=%s", (sys.argv[1].strip().lower(),))
u = c.fetchone()
if not u:
    sys.exit("Not changed: no user with that email.")
uid = u["id"] if isinstance(u, dict) else u[0]
c.execute("UPDATE users SET password=%s WHERE id=%s", (hash_pw(a), uid))
try: end_other_sessions(c, uid)
except Exception: conn.rollback(); c.execute("UPDATE users SET password=%s WHERE id=%s", (hash_pw(a), uid))
conn.commit(); conn.close()
print("Password changed.")
