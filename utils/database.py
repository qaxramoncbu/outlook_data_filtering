import sqlite3


def database_creation(today):
    # Connect to (or create) SQLite database
    conn = sqlite3.connect(f"users_data_{today}.db")
    cursor = conn.cursor()

    # Create table with four columns
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS users_outlook_data (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            unique_email TEXT UNIQUE,
            full_name TEXT,
            description TEXT,
            enable INTEGER,                    -- Yes/No → 1/0
            datasource TEXT,                   -- Internal / External
            authentication TEXT,               -- Internal / LDAP / OAuth
            role TEXT,                         -- e.g. "No rights", "Admin"
            groups TEXT,                       -- comma-separated or JSON
        
            mail_address TEXT,                  -- email address
            email_forwarding TEXT,              -- forwarded email (nullable)
        
            item_limit INTEGER,                 -- number of items
            disk_size_limit_kb INTEGER,           -- in kilobytes
            consumed_items INTEGER,
            consumed_size_kb INTEGER,
        
            outgoing_message_limit_kB INTEGER,    -- nullable
        
            last_login_utc DATETIME,                 -- ISO-8601 datetime
            publish_in_gal INTEGER,              -- Yes/No → 1/0
            clean_out_items INTEGER,             -- Yes/No → 1/0
            domain_restriction TEXT             -- "Domain defined"
            )
        """)

    print("✅ Database and table created successfully.")
    return True


def add_data(today, data):
    conn = sqlite3.connect(f"users_data_{today}.db")
    cursor = conn.cursor()
    sql="""
       INSERT OR IGNORE INTO users_outlook_data (unique_email, full_name, description, enable, datasource, 
       authentication, role, groups, mail_address, email_forwarding, item_limit, disk_size_limit_kb, consumed_items,
       consumed_size_kb, outgoing_message_limit_kb, last_login_utc, publish_in_gal, clean_out_items, domain_restriction)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
       """
    cursor.executemany(sql, data)
    conn.commit()  # commit once at the end
    conn.close()
    print(f'✅ {len(data)} rows were added to the database.')
    return True


def check_existence(name, today):
    # Connect to database
    conn = sqlite3.connect(f"users_data_{today}.db")
    cursor = conn.cursor()

    # Query for rows where either unique_email or full_name contains the first word
    cursor.execute("""
        SELECT * FROM users_outlook_data
        WHERE unique_email LIKE ? OR full_name LIKE ?
    """, (f'%{name}%', f'%{name}%'))
    results = cursor.fetchall()
    conn.close()
    # print(f'Name: {name}')
    # for result in results:
    #     print(result)
    print(f'{name}')
    return results
