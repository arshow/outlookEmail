import os
import shutil
import sqlite3
import tempfile

src = os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\User Data\Default\History")
if not os.path.exists(src):
    print("NO_HISTORY", src)
    raise SystemExit(0)
dst = os.path.join(tempfile.gettempdir(), "chrome-history-copy.sqlite")
shutil.copy2(src, dst)
con = sqlite3.connect(dst)
rows = con.execute(
    """
    SELECT url, title
    FROM urls
    WHERE url LIKE '%5000%'
       OR url LIKE '%5001%'
       OR url LIKE '%outlook%'
       OR title LIKE '%Outlook%'
       OR title LIKE '%邮件%'
       OR url LIKE '%together%'
    ORDER BY last_visit_time DESC
    LIMIT 40
    """
).fetchall()
print("COUNT", len(rows))
for url, title in rows:
    print((url or "")[:200], "|", (title or "")[:80])
