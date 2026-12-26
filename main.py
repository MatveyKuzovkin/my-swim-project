import os
import re
import sqlite3
import pandas as pd

# ============= НАСТРОЙКИ =============
DB_PATH = "competition.db"
INPUT_EXCEL = "data/competition_data.xlsx"
OUTPUT_EXCEL = "output/protocol_sorevnovaniy.xlsx"

# Очки за места (с 9-го места очков нет)
POINTS = {1: 10, 2: 8, 3: 6, 4: 5, 5: 4, 6: 3, 7: 2, 8: 1}
POINTS_SQL = (
    "CASE r.place "
    + " ".join(f"WHEN {place} THEN {score}" for place, score in POINTS.items())
    + " ELSE 0 END"
)

GENDERS = {"M": "Мужчины", "F": "Женщины"}


# ============= ОБРАБОТКА ЗНАЧЕНИЙ =============
def get_value(row, *names):
    """Возвращает первое непустое значение из перечисленных колонок"""
    for name in names:
        value = row.get(name)
        if value is not None and pd.notna(value) and str(value).strip():
            return str(value).strip()
    return None


def parse_time(value):
    """ММ,СС,сс или СС,сс -> секунды"""
    if value is None:
        return None
    parts = re.split(r"[,.]", value.replace(" ", ""))
    try:
        if len(parts) == 3:
            seconds = int(parts[0]) * 60 + float(f"{parts[1]}.{parts[2]}")
        else:
            seconds = float(".".join(parts))
    except ValueError:
        return None
    return round(seconds, 2) if seconds > 0 else None


def format_time(seconds):
    """Секунды -> М.СС.сс"""
    minutes, rest = divmod(int(round(seconds * 100)), 6000)
    secs, hundredths = divmod(rest, 100)
    return f"{minutes}.{secs:02d}.{hundredths:02d}"


def normalize_gender(value):
    g = (value or "").upper()
    if g in ("M", "М", "MALE", "МУЖ", "МУЖСКОЙ"):
        return "M"
    if g in ("F", "Ж", "FEMALE", "ЖЕН", "ЖЕНСКИЙ"):
        return "F"
    return None


# ============= БАЗА ДАННЫХ =============
def create_database():
    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)
    conn = sqlite3.connect(DB_PATH)
    conn.executescript("""
        CREATE TABLE teams (
            id INTEGER PRIMARY KEY,
            name TEXT NOT NULL UNIQUE
        );
        CREATE TABLE participants (
            id INTEGER PRIMARY KEY,
            team_id INTEGER NOT NULL REFERENCES teams(id),
            last_name TEXT NOT NULL,
            first_name TEXT NOT NULL,
            UNIQUE (team_id, last_name, first_name)
        );
        CREATE TABLE events (
            id INTEGER PRIMARY KEY,
            name TEXT NOT NULL UNIQUE
        );
        CREATE TABLE results (
            id INTEGER PRIMARY KEY,
            participant_id INTEGER NOT NULL REFERENCES participants(id),
            event_id INTEGER NOT NULL REFERENCES events(id),
            gender TEXT,
            time_seconds REAL NOT NULL,
            place INTEGER,
            UNIQUE (participant_id, event_id)
        );
    """)
    return conn


def get_id(conn, table, data):
    """Добавляет запись, если её ещё нет, и возвращает id"""
    columns = ", ".join(data)
    marks = ", ".join("?" for _ in data)
    where = " AND ".join(f"{column} = ?" for column in data)
    values = list(data.values())
    conn.execute(f"INSERT OR IGNORE INTO {table} ({columns}) VALUES ({marks})", values)
    return conn.execute(f"SELECT id FROM {table} WHERE {where}", values).fetchone()[0]


# ============= ЗАГРУЗКА =============
def load_data(conn):
    df = pd.read_excel(INPUT_EXCEL, sheet_name="Результаты", dtype=object)

    for index, row in df.iterrows():
        line = index + 2  # номер строки в Excel
        last = get_value(row, "last_name", "фамилия")
        first = get_value(row, "first_name", "имя")
        event = get_value(row, "event_name", "дисциплина")
        time = parse_time(get_value(row, "time_seconds", "время"))
        gender = normalize_gender(get_value(row, "gender", "пол"))
        team = get_value(row, "teams", "team", "команда") or "Без команды"

        if not (last and first and event and time):
            print(f"⚠️ Строка {line} пропущена: нет имени, дисциплины или времени")
            continue
        if not gender:
            print(f"⚠️ Строка {line}: не указан пол, место не будет посчитано")

        team_id = get_id(conn, "teams", {"name": team})
        participant_id = get_id(conn, "participants", {
            "team_id": team_id, "last_name": last, "first_name": first})
        event_id = get_id(conn, "events", {"name": event})

        cursor = conn.execute(
            "INSERT OR IGNORE INTO results (participant_id, event_id, gender, time_seconds) "
            "VALUES (?, ?, ?, ?)",
            (participant_id, event_id, gender, time))
        if cursor.rowcount == 0:
            print(f"⚠️ Строка {line}: повторный результат, оставлен первый")
    conn.commit()


def calculate_places(conn):
    """Одинаковое время даёт одинаковое место"""
    rows = conn.execute("""
        SELECT RANK() OVER (PARTITION BY event_id, gender ORDER BY time_seconds), id
        FROM results WHERE gender IS NOT NULL
    """).fetchall()
    conn.executemany("UPDATE results SET place = ? WHERE id = ?", rows)
    conn.commit()


# ============= ОТЧЁТЫ =============
def event_table(conn, event_id, gender):
    df = pd.read_sql_query("""
        SELECT r.place AS Место, t.name AS Команда, p.last_name AS Фамилия,
               p.first_name AS Имя, r.time_seconds AS Время
        FROM results r
        JOIN participants p ON r.participant_id = p.id
        JOIN teams t ON p.team_id = t.id
        WHERE r.event_id = ? AND r.gender = ?
        ORDER BY r.place, p.last_name
    """, conn, params=(event_id, gender))
    df["Время"] = df["Время"].map(format_time)
    return df


def team_table(conn, gender=None):
    condition = "AND r.gender = ?" if gender else ""
    return pd.read_sql_query(f"""
        SELECT t.name AS Команда, COUNT(DISTINCT p.id) AS Участников,
               SUM({POINTS_SQL}) AS Очки
        FROM results r
        JOIN participants p ON r.participant_id = p.id
        JOIN teams t ON p.team_id = t.id
        WHERE r.place IS NOT NULL {condition}
        GROUP BY t.id
        ORDER BY Очки DESC
    """, conn, params=(gender,) if gender else ())


def sheet_name(event, gender):
    clean = re.sub(r"[\[\]:*?/\\]", " ", event)
    return f"{clean[:27]} ({'М' if gender == 'M' else 'Ж'})"


def build_report(conn):
    events = conn.execute("SELECT id, name FROM events ORDER BY name").fetchall()

    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        team_table(conn).to_excel(writer, sheet_name="Командный зачет", index=False)
        for gender in GENDERS:
            name = f"Командный зачет ({'М' if gender == 'M' else 'Ж'})"
            team_table(conn, gender).to_excel(writer, sheet_name=name, index=False)

        for event_id, event in events:
            print(f"\n📏 {event}")
            for gender, title in GENDERS.items():
                df = event_table(conn, event_id, gender)
                print(f"\n{title}:")
                if df.empty:
                    print("Нет участников")
                    continue
                print(df.to_string(index=False))
                df.to_excel(writer, sheet_name=sheet_name(event, gender), index=False)


# ============= ПОИСК =============
def search_results(conn):
    conn.create_function("fold", 1, str.casefold)  # чтобы регистр букв не мешал
    while True:
        last = input("\n🔍 Фамилия (Enter — выход): ").strip()
        if not last:
            break
        rows = conn.execute("""
            SELECT p.first_name, p.last_name, e.name, r.time_seconds, r.place
            FROM results r
            JOIN participants p ON r.participant_id = p.id
            JOIN events e ON r.event_id = e.id
            WHERE fold(p.last_name) = fold(?)
            ORDER BY e.name
        """, (last,)).fetchall()

        if not rows:
            print("Никого не найдено")
        for first, surname, event, seconds, place in rows:
            print(f"{first} {surname} | {event} | {format_time(seconds)} | место: {place or '—'}")


# ============= ГЛАВНАЯ =============
def main():
    if not os.path.exists(INPUT_EXCEL):
        print(f"❌ Файл {INPUT_EXCEL} не найден!")
        return
    os.makedirs("output", exist_ok=True)

    conn = create_database()
    load_data(conn)
    calculate_places(conn)
    build_report(conn)
    print(f"\n✅ Готово! Протокол: {OUTPUT_EXCEL}")
    search_results(conn)
    conn.close()


if __name__ == "__main__":
    main()
