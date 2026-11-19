import sqlite3, json, sys

con = sqlite3.connect("orchestrator.db", timeout=30)
cur = con.cursor()
cur.execute("SELECT id, created_by FROM ap_aging_runs WHERE length(created_by) > 40")
rows = cur.fetchall()
updates = []
for rid, raw in rows:
    safe = "unknown"
    try:
        obj = json.loads(raw)
        safe = obj.get("display_name") or obj.get("sap_username") or "unknown"
    except Exception:
        safe = "unknown"
    updates.append((safe, rid))

for safe, rid in updates:
    cur.execute("UPDATE ap_aging_runs SET created_by = ? WHERE id = ?", (safe, rid))

con.commit()

# Verify — print only id + new safe value + length of what was replaced, never the old content
cur.execute("SELECT id, created_by, length(created_by) FROM ap_aging_runs ORDER BY id")
for r in cur.fetchall():
    print(r)
con.close()
print("DONE:", len(updates), "rows redacted")
