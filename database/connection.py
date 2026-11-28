import mysql.connector
from mysql.connector import Error


def get_db_connection():
    try:
        connection = mysql.connector.connect(
            host="localhost",
            user="root",
            password="Dar_2006**",
            database="smartspend",
            port=3306
        )

        if connection.is_connected():
            print("SmartSpend MySQL Connected Successfully!")

        return connection

    except Error as e:
        print("Database Connection Error:", e)
        return None