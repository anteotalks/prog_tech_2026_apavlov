import csv
import sqlite3

import settings


con = sqlite3.connect(settings.DB_PATH)
con.row_factory = sqlite3.Row

cursor = con.execute("SELECT * FROM letopisec")
rows = cursor.fetchall()
columns = [d[0] for d in cursor.description]

with open("letopisec.csv", "w", newline="", encoding="utf-8-sig") as f:
    writer = csv.DictWriter(f, fieldnames=columns)
    writer.writeheader()
    for row in rows:
        writer.writerow(dict(row))

con.close()
print(f"Выгружено {len(rows)} записей в letopisec.csv")
