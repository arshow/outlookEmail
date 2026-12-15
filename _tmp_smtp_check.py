import sqlite3

con = sqlite3.connect("/var/lib/outlook-email/data/outlook_accounts.db")
rows = con.execute(
    "SELECT name, sql FROM sqlite_master WHERE type = 'trigger'"
).fetchall()
print("TRIGGERS", rows)
