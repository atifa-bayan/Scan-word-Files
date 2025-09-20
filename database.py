import sqlite3
from flask import g  #used for database connection

def connect_to_database():
    db = sqlite3.connect('C:/Users/ATZA/Desktop/Temp/quiz_app/quizapp.db')
    db.row_factory = sqlite3.Row
    return db
def getDatabase():
    if not hasattr (g, "quizapp_db"):
        g.quizapp_db = connect_to_database()
    return g.quizapp_db


