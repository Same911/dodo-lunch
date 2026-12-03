import gspread, json

info = json.load(open("service_key.json", encoding="utf-8"))
print("Почта из ключа :", info["client_email"])

gc = gspread.service_account(filename="service_key.json")
tables = gc.openall()
print("Таблиц, к которым есть доступ:", len(tables))
for s in tables:
    print("  -", s.title)