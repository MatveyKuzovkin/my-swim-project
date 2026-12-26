import os
import pandas as pd

rows = [
    ("Волнов", "Тим", "50 м кроль", "00,39,40", "M", "Дельфины"),
    ("Рыбкин", "Лев", "50 м кроль", "00,41,38", "M", "Акулы"),
    ("Морская", "Ника", "50 м кроль", "00,48,29", "F", "Дельфины"),
    ("Ракушкина", "Мия", "50 м кроль", "00,55,50", "F", "Акулы"),
    ("Волнов", "Тим", "100 м брасс", "01,33,53", "M", "Дельфины"),
    ("Рыбкин", "Лев", "100 м брасс", "01,37,93", "M", "Акулы"),
]
columns = ["last_name", "first_name", "event_name",
           "time_seconds", "gender", "teams"]

os.makedirs("data", exist_ok=True)
pd.DataFrame(rows, columns=columns).to_excel(
    "data/competition_data.xlsx", sheet_name="Результаты", index=False)
print("Пример данных создан")
