"""Optional: load sample data so the grid/search/export can be demoed instantly."""
import sqlite3, app
rows = [
 ("Aarav Sharma","9876543210","aarav@example.com","Male","Mumbai","12 Marine Drive, Mumbai"),
 ("Priya Nair","9123456780","priya@example.com","Female","Pune","45 FC Road, Pune"),
 ("Rohan Mehta","9988776655","rohan@example.com","Male","Mumbai","7 Andheri West, Mumbai"),
 ("Sneha Patil","9090909090","sneha@example.com","Female","Nashik","22 College Road, Nashik"),
 ("Alex Kim","9000011111","alex@example.com","Other","Delhi","9 Connaught Place, Delhi"),
]
with sqlite3.connect(app.DB_PATH) as db:
    db.executemany("INSERT INTO enquiries (name,phone,email,gender,location,address) VALUES (?,?,?,?,?,?)", rows)
print("Seeded", len(rows), "rows")
