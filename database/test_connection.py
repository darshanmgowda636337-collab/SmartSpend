from database.connection import get_db_connection

connection = get_db_connection()

if connection:
    cursor = connection.cursor()

    cursor.execute("SHOW TABLES")

    tables = cursor.fetchall()

    print("\nSmartSpend Database Tables:")

    for table in tables:
        print(table[0])

    cursor.close()
    connection.close()

    print("\nDatabase Test Successful!")
else:
    print("Database Connection Failed!")