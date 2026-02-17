from peewee import *

db = SqliteDatabase("./demo.db")

class Gorev(Model):
    task = CharField()
    prior = IntegerField()
    done = BooleanField(default=False)

    class Meta():
        database = db

db.connect()
db.create_tables([Gorev])

Gorev.create(task="do pract", prior=1)
Gorev.create(task="demo123", prior=2)
Gorev.create(task="yemek ye", prior=2, done=True)


print("Gorevler: ")

for i in Gorev.select():
    durum = "Done" if i.done else "Not yet"
    print(f"{durum} {i.task} (Oncelik: {i.prior})")





