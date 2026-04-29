import os
import re
import sqlite3
import hashlib
from datetime import datetime, date, time, timedelta

import pandas as pd
import streamlit as st

# =========================
# CONFIG
# =========================
st.set_page_config(page_title="Fantasy Mundial", layout="wide")

DB_PATH = "fantasy.db"
EXCEL_PATH = "data.xlsx"

ADMIN_PASSWORD = st.secrets.get("ADMIN_PASSWORD", os.getenv("ADMIN_PASSWORD", "admin"))
DEFAULT_KICKOFF_TIME = st.secrets.get("DEFAULT_KICKOFF_TIME", os.getenv("DEFAULT_KICKOFF_TIME", "18:00"))
LOCK_MINUTES_BEFORE = int(st.secrets.get("LOCK_MINUTES_BEFORE", os.getenv("LOCK_MINUTES_BEFORE", "0")))
ALLOW_PLACEHOLDER_BETS = str(st.secrets.get("ALLOW_PLACEHOLDER_BETS", os.getenv("ALLOW_PLACEHOLDER_BETS", "true"))).lower() == "true"

DEFAULT_RULES = {
    "Resultado Exato": 10,
    "Acertar Vencedor/Empate": 4,
    "Acertar Golos Marcados (uma equipa)": 1,  # 1 ponto por equipa (A e B), até 2
}

PLACEHOLDER_PATTERNS = [
    r"^Vencedor\s+Jogo\s+\d+$",
    r"^Perdedor\s+Jogo\s+\d+$",
    r"^\d+[A-Z]$",     # 1A, 2B, 3C
    r"/",              # 3A/C/D...
]

# =========================
# DB HELPERS
# =========================

def get_conn():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS participants (
        id INTEGER PRIMARY KEY,
        name TEXT NOT NULL UNIQUE,
        team_name TEXT,
        pin_hash TEXT,
        pin_salt TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS matches (
        id INTEGER PRIMARY KEY,
        match_date TEXT,     -- YYYY-MM-DD
        kickoff_dt TEXT,     -- YYYY-MM-DD HH:MM (naive)
        phase TEXT,
        city TEXT,
        team_a TEXT,
        team_b TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS bets (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        participant_id INTEGER NOT NULL,
        match_id INTEGER NOT NULL,
        goals_a INTEGER NOT NULL,
        goals_b INTEGER NOT NULL,
        updated_at TEXT NOT NULL,
        UNIQUE(participant_id, match_id),
        FOREIGN KEY(participant_id) REFERENCES participants(id),
        FOREIGN KEY(match_id) REFERENCES matches(id)
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS results (
        match_id INTEGER PRIMARY KEY,
        goals_a INTEGER,
        goals_b INTEGER,
        updated_at TEXT,
        FOREIGN KEY(match_id) REFERENCES matches(id)
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS rules (
        condition TEXT PRIMARY KEY,
        points INTEGER NOT NULL
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS settings (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL
    )
    """)

    # defaults
    cur.execute("INSERT OR IGNORE INTO settings(key, value) VALUES('allow_placeholder_bets', ?)", (str(ALLOW_PLACEHOLDER_BETS).lower(),))
    cur.execute("INSERT OR IGNORE INTO settings(key, value) VALUES('default_kickoff_time', ?)", (DEFAULT_KICKOFF_TIME,))
    cur.execute("INSERT OR IGNORE INTO settings(key, value) VALUES('lock_minutes_before', ?)", (str(LOCK_MINUTES_BEFORE),))

    for cond, pts in DEFAULT_RULES.items():
        cur.execute("INSERT OR IGNORE INTO rules(condition, points) VALUES(?, ?)", (cond, int(pts)))

    conn.commit()
    conn.close()


def query_df(sql, params=()):
    conn = get_conn()
    df = pd.read_sql_query(sql, conn, params=params)
    conn.close()
    return df


def exec_sql(sql, params=()):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(sql, params)
    conn.commit()
    conn.close()


def exec_many(sql, rows):
    conn = get_conn()
    cur = conn.cursor()
    cur.executemany(sql, rows)
    conn.commit()
    conn.close()


# =========================
# SETTINGS
# =========================

def get_setting(key: str, fallback: str) -> str:
    df = query_df("SELECT value FROM settings WHERE key=?", (key,))
    if df.empty:
        return fallback
    return str(df["value"].iloc[0])


def allow_placeholder_bets_setting() -> bool:
    return get_setting("allow_placeholder_bets", str(ALLOW_PLACEHOLDER_BETS).lower()).lower() == "true"


def lock_minutes_before_setting() -> int:
    try:
        return int(get_setting("lock_minutes_before", str(LOCK_MINUTES_BEFORE)))
    except Exception:
        return LOCK_MINUTES_BEFORE


def default_kickoff_setting() -> str:
    return get_setting("default_kickoff_time", DEFAULT_KICKOFF_TIME)


# =========================
# EXCEL IMPORT (first run)
# =========================

def read_sheet_robust(file_path: str, sheet_name: str, expected_cols=None) -> pd.DataFrame:
    expected_cols = expected_cols or []
    df = pd.read_excel(file_path, sheet_name=sheet_name, engine="openpyxl")
    if expected_cols and not set(expected_cols).issubset(set(df.columns)):
        df2 = pd.read_excel(file_path, sheet_name=sheet_name, header=1, engine="openpyxl")
        if set(expected_cols).issubset(set(df2.columns)):
            return df2
    return df


def db_is_empty() -> bool:
    df = query_df("SELECT COUNT(*) AS n FROM matches")
    return int(df["n"].iloc[0]) == 0


def parse_default_kickoff(dt_date: date) -> datetime:
    hh, mm = default_kickoff_setting().split(":")
    return datetime.combine(dt_date, time(int(hh), int(mm)))


def import_from_excel_if_needed():
    if not os.path.exists(EXCEL_PATH):
        return
    if not db_is_empty():
        return

    equipas = read_sheet_robust(EXCEL_PATH, "Equipas",
                                expected_cols=["ID_Participante", "Nome_Participante", "Nome_Equipa"])
    jogos = read_sheet_robust(EXCEL_PATH, "Jogos",
                              expected_cols=["ID_Jogo", "Data", "Fase", "Cidade", "Equipa_A", "Equipa_B"])
    try:
        apostas = read_sheet_robust(EXCEL_PATH, "Apostas",
                                    expected_cols=["ID_Aposta", "ID_Participante", "ID_Jogo", "Aposta_Golos_A", "Aposta_Golos_B"])
    except Exception:
        apostas = pd.DataFrame(columns=["ID_Aposta", "ID_Participante", "ID_Jogo", "Aposta_Golos_A", "Aposta_Golos_B"])

    try:
        resultados = read_sheet_robust(EXCEL_PATH, "Resultados",
                                       expected_cols=["ID_Jogo", "Resultado_Golos_A", "Resultado_Golos_B"])
    except Exception:
        resultados = pd.DataFrame(columns=["ID_Jogo", "Resultado_Golos_A", "Resultado_Golos_B"])

    try:
        regras = read_sheet_robust(EXCEL_PATH, "Regras", expected_cols=["Condicao", "Pontos"])
    except Exception:
        regras = pd.DataFrame({"Condicao": list(DEFAULT_RULES.keys()), "Pontos": list(DEFAULT_RULES.values())})

    # normalize
    jogos["Data"] = pd.to_datetime(jogos["Data"], errors="coerce").dt.date

    # participants
    part_rows = []
    for _, r in equipas.iterrows():
        try:
            pid = int(r["ID_Participante"])
            name = str(r["Nome_Participante"]).strip()
            team = str(r.get("Nome_Equipa", "")).strip()
            if name:
                part_rows.append((pid, name, team))
        except Exception:
            continue
    if part_rows:
        exec_many("INSERT OR IGNORE INTO participants(id, name, team_name) VALUES(?, ?, ?)", part_rows)

    # matches
    match_rows = []
    for _, r in jogos.iterrows():
        try:
            mid = int(r["ID_Jogo"])
            d = r["Data"]
            if pd.isna(d):
                continue
            kd = parse_default_kickoff(d).strftime("%Y-%m-%d %H:%M")
            match_rows.append((
                mid,
                d.strftime("%Y-%m-%d"),
                kd,
                str(r.get("Fase", "")).strip(),
                str(r.get("Cidade", "")).strip(),
                str(r.get("Equipa_A", "")).strip(),
                str(r.get("Equipa_B", "")).strip(),
            ))
        except Exception:
            continue

    if match_rows:
        exec_many("""INSERT OR IGNORE INTO matches
                    (id, match_date, kickoff_dt, phase, city, team_a, team_b)
                    VALUES(?, ?, ?, ?, ?, ?, ?)""", match_rows)

    # rules
    if regras is not None and {"Condicao", "Pontos"}.issubset(regras.columns):
        conn = get_conn()
        cur = conn.cursor()
        for _, r in regras.iterrows():
            cond = str(r["Condicao"]).strip()
            try:
                pts = int(r["Pontos"])
            except Exception:
                continue
            cur.execute("""INSERT INTO rules(condition, points)
                           VALUES(?, ?)
                           ON CONFLICT(condition) DO UPDATE SET points=excluded.points""", (cond, pts))
        conn.commit()
        conn.close()

    # bets (upsert)
    conn = get_conn()
    cur = conn.cursor()
    for _, r in apostas.iterrows():
        try:
            pid = int(r["ID_Participante"])
            mid = int(r["ID_Jogo"])
            ga = int(r["Aposta_Golos_A"])
            gb = int(r["Aposta_Golos_B"])
        except Exception:
            continue
        cur.execute("""
            INSERT INTO bets(participant_id, match_id, goals_a, goals_b, updated_at)
            VALUES(?, ?, ?, ?, ?)
            ON CONFLICT(participant_id, match_id)
            DO UPDATE SET goals_a=excluded.goals_a, goals_b=excluded.goals_b, updated_at=excluded.updated_at
        """, (pid, mid, ga, gb, datetime.now().isoformat(timespec="seconds")))
    conn.commit()
    conn.close()

    # results (upsert only if present)
    conn = get_conn()
    cur = conn.cursor()
    for _, r in resultados.iterrows():
        try:
            mid = int(r["ID_Jogo"])
        except Exception:
            continue
        ra = pd.to_numeric(r.get("Resultado_Golos_A", None), errors="coerce")
        rb = pd.to_numeric(r.get("Resultado_Golos_B", None), errors="coerce")
        if pd.isna(ra) or pd.isna(rb):
            continue
        cur.execute("""
            INSERT INTO results(match_id, goals_a, goals_b, updated_at)
            VALUES(?, ?, ?, ?)
            ON CONFLICT(match_id)
            DO UPDATE SET goals_a=excluded.goals_a, goals_b=excluded.goals_b, updated_at=excluded.updated_at
        """, (mid, int(ra), int(rb), datetime.now().isoformat(timespec="seconds")))
    conn.commit()
    conn.close()


# =========================
# AUTH (PIN optional)
# =========================

def hash_pin(pin: str, salt: str) -> str:
    return hashlib.sha256((salt + pin).encode("utf-8")).hexdigest()


def needs_pin(participant_id: int) -> bool:
    df = query_df("SELECT pin_hash FROM participants WHERE id=?", (participant_id,))
    if df.empty:
        return False
    val = df["pin_hash"].iloc[0]
    return bool(val) and str(val).strip() != ""


def verify_pin(participant_id: int, pin: str) -> bool:
    df = query_df("SELECT pin_hash, pin_salt FROM participants WHERE id=?", (participant_id,))
    if df.empty:
        return False
    pin_hash = df["pin_hash"].iloc[0]
    salt = df["pin_salt"].iloc[0]
    if not pin_hash or not salt:
        return False
    return hash_pin(pin, str(salt)) == str(pin_hash)


def set_pin(participant_id: int, pin: str):
    salt = hashlib.sha256(os.urandom(32)).hexdigest()[:16]
    pin_hash = hash_pin(pin, salt)
    exec_sql("UPDATE participants SET pin_hash=?, pin_salt=? WHERE id=?", (pin_hash, salt, participant_id))


# =========================
# SCORING
# =========================

def get_rules_dict() -> dict:
    df = query_df("SELECT condition, points FROM rules")
    rules = DEFAULT_RULES.copy()
    for _, r in df.iterrows():
        rules[str(r["condition"]).strip()] = int(r["points"])
    return rules


def match_sign(a: int, b: int) -> int:
    if a > b:
        return 1
    if a == b:
        return 0
    return -1


def calc_points(ap_a, ap_b, res_a, res_b, rules: dict) -> int:
    if any(pd.isna(x) for x in [ap_a, ap_b, res_a, res_b]):
        return 0
    ap_a, ap_b, res_a, res_b = int(ap_a), int(ap_b), int(res_a), int(res_b)

    exato = int(rules.get("Resultado Exato", 10))
    vencedor = int(rules.get("Acertar Vencedor/Empate", 4))
    golos_eq = int(rules.get("Acertar Golos Marcados (uma equipa)", 1))

    if ap_a == res_a and ap_b == res_b:
        return exato

    pts = 0
    if match_sign(ap_a, ap_b) == match_sign(res_a, res_b):
        pts += vencedor

    if ap_a == res_a:
        pts += golos_eq
    if ap_b == res_b:
        pts += golos_eq

    return pts


# =========================
# LOCKS + PLACEHOLDERS
# =========================

def is_placeholder_team(team: str) -> bool:
    t = str(team).strip()
    if not t:
        return True
    for p in PLACEHOLDER_PATTERNS:
        if re.search(p, t, flags=re.IGNORECASE):
            return True
    return False


def match_kickoff_dt(match_row) -> datetime:
    kd = match_row["kickoff_dt"]
    try:
        return datetime.strptime(kd, "%Y-%m-%d %H:%M")
    except Exception:
        d = datetime.strptime(match_row["match_date"], "%Y-%m-%d").date()
        hh, mm = default_kickoff_setting().split(":")
        return datetime.combine(d, time(int(hh), int(mm)))


def is_bet_locked(match_row) -> bool:
    kickoff = match_kickoff_dt(match_row)
    lock_time = kickoff - timedelta(minutes=lock_minutes_before_setting())
    return datetime.now() >= lock_time


# =========================
# UPDATES
# =========================

def upsert_bet(participant_id: int, match_id: int, goals_a: int, goals_b: int):
    now = datetime.now().isoformat(timespec="seconds")
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO bets(participant_id, match_id, goals_a, goals_b, updated_at)
        VALUES(?, ?, ?, ?, ?)
        ON CONFLICT(participant_id, match_id)
        DO UPDATE SET goals_a=excluded.goals_a, goals_b=excluded.goals_b, updated_at=excluded.updated_at
    """, (participant_id, match_id, int(goals_a), int(goals_b), now))
    conn.commit()
    conn.close()


def upsert_result(match_id: int, goals_a: int, goals_b: int):
    now = datetime.now().isoformat(timespec="seconds")
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO results(match_id, goals_a, goals_b, updated_at)
        VALUES(?, ?, ?, ?)
        ON CONFLICT(match_id)
        DO UPDATE SET goals_a=excluded.goals_a, goals_b=excluded.goals_b, updated_at=excluded.updated_at
    """, (match_id, int(goals_a), int(goals_b), now))
    conn.commit()
    conn.close()


# =========================
# BACKUP EXPORT
# =========================

def export_backup_to_excel(path: str = "backup_export.xlsx") -> str:
    participants = query_df("SELECT id AS ID_Participante, name AS Nome_Participante, team_name AS Nome_Equipa FROM participants ORDER BY id")
    matches = query_df("""
        SELECT id AS ID_Jogo,
               match_date AS Data,
               kickoff_dt AS Kickoff,
               phase AS Fase,
               city AS Cidade,
               team_a AS Equipa_A,
               team_b AS Equipa_B
        FROM matches
        ORDER BY match_date, id
    """)
    bets = query_df("""
        SELECT id AS ID_Aposta,
               participant_id AS ID_Participante,
               match_id AS ID_Jogo,
               goals_a AS Aposta_Golos_A,
               goals_b AS Aposta_Golos_B,
               updated_at AS AtualizadoEm
        FROM bets
        ORDER BY match_id, participant_id
    """)
    results = query_df("""
        SELECT match_id AS ID_Jogo,
               goals_a AS Resultado_Golos_A,
               goals_b AS Resultado_Golos_B,
               updated_at AS AtualizadoEm
        FROM results
        ORDER BY match_id
    """)
    rules_df = query_df("SELECT condition AS Condicao, points AS Pontos FROM rules ORDER BY condition")

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        participants.to_excel(writer, sheet_name="Equipas", index=False)
        matches.to_excel(writer, sheet_name="Jogos", index=False)
        bets.to_excel(writer, sheet_name="Apostas", index=False)
        results.to_excel(writer, sheet_name="Resultados", index=False)
        rules_df.to_excel(writer, sheet_name="Regras", index=False)

    return path


# =========================
# OPTIONAL: FIFA SYNC (best-effort)
# =========================

def fifa_sync_best_effort():
    """
    Best-effort sync of kickoff times from FIFA fixtures page.

    IMPORTANT: FIFA pages can be dynamic; this may not work depending on changes.
    If it fails, you can still edit kickoffs manually in Admin.
    """
    try:
        import requests
    except Exception as e:
        return False, f"requests não disponível: {e}"

    # Página oficial onde os fixtures/horas aparecem (pode mudar estrutura)
    url = "https://www.fifa.com/en/tournaments/mens/worldcup/canadamexicousa2026/scores-fixtures"

    try:
        html = requests.get(url, timeout=20).text
        tables = pd.read_html(html)
    except Exception as e:
        return False, f"Não consegui ler tabelas do site: {e}"

    # A FIFA pode mudar HTML -> preferimos não escrever nada automaticamente sem mapping estável.
    if not tables:
        return False, "Sem tabelas detectadas."

    # Heurística: procurar tabela com Date/Time (pode não existir)
    for t in tables:
        cols = [str(c).lower() for c in t.columns]
        if any("date" in c for c in cols) and any("time" in c for c in cols):
            # Para evitar estragar kickoffs com mapping errado:
            return False, "Tabela encontrada, mas mapeamento automático não está configurado (evitar erros)."

    return False, "Estrutura da página não compatível com o sincronizador (por agora)."


# =========================
# UI HELPERS
# =========================

def format_match_label(r) -> str:
    kickoff = match_kickoff_dt(r).strftime("%H:%M")
    return f"#{int(r['id'])} • {r['match_date']} {kickoff} • {r['phase']} • {r['team_a']} vs {r['team_b']} ({r['city']})"


# =========================
# BOOT
# =========================
init_db()
import_from_excel_if_needed()


@st.cache_data(show_spinner=False, ttl=5)
def load_participants():
    return query_df("SELECT id, name, team_name FROM participants ORDER BY name")


@st.cache_data(show_spinner=False, ttl=5)
def load_matches():
    return query_df("SELECT * FROM matches ORDER BY match_date, id")


@st.cache_data(show_spinner=False, ttl=5)
def load_bets():
    return query_df("SELECT * FROM bets")


@st.cache_data(show_spinner=False, ttl=5)
def load_results():
    return query_df("SELECT * FROM results")


participants_df = load_participants()
matches_df = load_matches()
bets_df = load_bets()
results_df = load_results()

# =========================
# SIDEBAR LOGIN
# =========================
st.sidebar.title("Login")

if participants_df.empty:
    st.error("Sem participantes. Verifica o Excel (sheet Equipas) e reinicia.")
    st.stop()

user_name = st.sidebar.selectbox("Escolhe o teu nome", participants_df["name"].tolist())
user_row = participants_df[participants_df["name"] == user_name].iloc[0]
user_id = int(user_row["id"])
team_name = str(user_row.get("team_name", "") or "")
st.sidebar.success(f"👤 {user_name}  |  🛡️ {team_name}")

pin_ok = True
if needs_pin(user_id):
    pin = st.sidebar.text_input("PIN", type="password")
    if not pin:
        pin_ok = False
        st.sidebar.info("Introduz o PIN para continuar")
    else:
        pin_ok = verify_pin(user_id, pin)
        if not pin_ok:
            st.sidebar.error("PIN incorreto")

menu = st.sidebar.radio("Menu", ["Apostas", "Resultados (Admin)", "Ranking", "Definições"])

if not pin_ok:
    st.warning("Sessão bloqueada: PIN necessário.")
    st.stop()

# =========================
# PAGE: APOSTAS
# =========================
if menu == "Apostas":
    st.title("📝 Apostas")

    my_bets = bets_df[bets_df["participant_id"] == user_id].copy()
    my_bets_map = {int(r["match_id"]): (int(r["goals_a"]), int(r["goals_b"])) for _, r in my_bets.iterrows()}

    # Filters
    col1, col2, col3, col4 = st.columns([1.2, 1.2, 1.2, 1])
    phases = ["(todas)"] + sorted([p for p in matches_df["phase"].dropna().unique().tolist()])
    with col1:
        phase_sel = st.selectbox("Fase", phases)
    with col2:
        date_list = sorted(matches_df["match_date"].dropna().unique().tolist())
        date_sel = st.selectbox("Data", ["(todas)"] + date_list)
    with col3:
        q = st.text_input("Pesquisa (equipa/cidade)", value="").strip().lower()
    with col4:
        show_locked = st.toggle("Mostrar bloqueados", value=False)

    view = matches_df.copy()
    if phase_sel != "(todas)":
        view = view[view["phase"] == phase_sel]
    if date_sel != "(todas)":
        view = view[view["match_date"] == date_sel]
    if q:
        view = view[
            view["team_a"].str.lower().str.contains(q, na=False)
            | view["team_b"].str.lower().str.contains(q, na=False)
            | view["city"].str.lower().str.contains(q, na=False)
        ]

    allow_ph = allow_placeholder_bets_setting()
    st.caption(
        f"⚙️ Bloqueio: {lock_minutes_before_setting()} min antes do kickoff. "
        f"Placeholders: {'permitidos' if allow_ph else 'bloqueados'}."
    )

    tab_upcoming, tab_my = st.tabs(["📌 Próximos jogos", "✅ Minhas apostas"])

    with tab_upcoming:
        if view.empty:
            st.info("Sem jogos com esses filtros.")
        else:
            for _, r in view.iterrows():
                match_id = int(r["id"])
                placeholder = is_placeholder_team(r["team_a"]) or is_placeholder_team(r["team_b"])
                locked = is_bet_locked(r)

                if locked and not show_locked:
                    continue

                with st.expander(format_match_label(r), expanded=False):
                    badges = []
                    if placeholder:
                        badges.append("🧩 Equipas por definir")
                    if locked:
                        badges.append("🔒 Bloqueado")
                    if match_id in my_bets_map:
                        badges.append("✅ Já apostaste")
                    if badges:
                        st.write(" • ".join(badges))

                    if placeholder and not allow_ph:
                        st.warning("Este jogo ainda tem equipas por definir. Apostas desativadas (configuração).")
                        continue

                    if locked:
                        if match_id in my_bets_map:
                            ga0, gb0 = my_bets_map[match_id]
                            st.info(f"A tua aposta: {r['team_a']} {ga0} - {gb0} {r['team_b']}")
                        else:
                            st.info("Sem aposta guardada.")
                        continue

                    default_a, default_b = my_bets_map.get(match_id, (0, 0))
                    c1, c2, c3, c4 = st.columns([1.2, 0.2, 1.2, 1])
                    with c1:
                        st.markdown(f"**{r['team_a']}**")
                        ga = st.number_input("Golos A", min_value=0, max_value=20, value=int(default_a), key=f"ga_{match_id}")
                    with c2:
                        st.markdown("**vs**")
                    with c3:
                        st.markdown(f"**{r['team_b']}**")
                        gb = st.number_input("Golos B", min_value=0, max_value=20, value=int(default_b), key=f"gb_{match_id}")
                    with c4:
                        st.write("")
                        if st.button("💾 Guardar", key=f"save_{match_id}"):
                            upsert_bet(user_id, match_id, ga, gb)
                            st.success("Aposta guardada ✅")
                            st.cache_data.clear()
                            st.rerun()

    with tab_my:
        st.subheader("✅ Minhas apostas")
        if my_bets.empty:
            st.write("Ainda não tens apostas.")
        else:
            my = my_bets.merge(matches_df, left_on="match_id", right_on="id", how="left")
            show = my[[
                "match_id", "match_date", "phase", "city", "team_a", "team_b", "goals_a", "goals_b", "updated_at"
            ]].copy()
            show = show.rename(columns={
                "match_id": "ID_Jogo", "match_date": "Data", "phase": "Fase", "city": "Cidade",
                "team_a": "Equipa_A", "team_b": "Equipa_B",
                "goals_a": "Aposta_A", "goals_b": "Aposta_B",
                "updated_at": "AtualizadoEm",
            }).sort_values(["Data", "ID_Jogo"])
            st.dataframe(show, use_container_width=True)


# =========================
# PAGE: ADMIN
# =========================
elif menu == "Resultados (Admin)":
    st.title("📊 Resultados (Admin)")
    pwd = st.text_input("Password de Admin", type="password")
    if pwd != ADMIN_PASSWORD:
        st.warning("Acesso restrito.")
        st.stop()

    t1, t2, t3, t4, t5 = st.tabs(["✅ Resultados", "🕒 Locks/Kickoff", "👤 PINs", "⚙️ Regras", "📤 Backup"])

    with t1:
        st.subheader("Inserir/editar resultados")
        options = matches_df["id"].tolist()
        selected = st.selectbox(
            "Jogo",
            options,
            format_func=lambda mid: format_match_label(matches_df[matches_df["id"] == mid].iloc[0]),
        )
        match_row = matches_df[matches_df["id"] == selected].iloc[0]

        res_row = results_df[results_df["match_id"] == int(selected)]
        ra_def, rb_def = 0, 0
        if not res_row.empty and pd.notna(res_row["goals_a"].iloc[0]) and pd.notna(res_row["goals_b"].iloc[0]):
            ra_def = int(res_row["goals_a"].iloc[0])
            rb_def = int(res_row["goals_b"].iloc[0])

        c1, c2, c3 = st.columns([1, 1, 1])
        with c1:
            st.markdown(f"**{match_row['team_a']}**")
            ra = st.number_input("Golos A (real)", min_value=0, max_value=20, value=int(ra_def), key="ra")
        with c2:
            st.markdown(f"**{match_row['team_b']}**")
            rb = st.number_input("Golos B (real)", min_value=0, max_value=20, value=int(rb_def), key="rb")
        with c3:
            st.write("")
            if st.button("💾 Guardar resultado"):
                upsert_result(int(selected), int(ra), int(rb))
                st.success("Resultado guardado ✅")
                st.cache_data.clear()
                st.rerun()

    with t2:
        st.subheader("Locks/Kickoff")
        lock_mins = st.number_input(
            "Bloquear apostas X minutos antes do kickoff",
            min_value=0,
            max_value=1440,
            value=lock_minutes_before_setting(),
            step=5,
        )
        allow_ph = st.toggle("Permitir apostas em placeholders", value=allow_placeholder_bets_setting())
        default_time = st.text_input("Hora padrão (HH:MM)", value=default_kickoff_setting())

        if st.button("💾 Guardar definições"):
            exec_sql(
                "INSERT INTO settings(key, value) VALUES('lock_minutes_before', ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (str(int(lock_mins)),),
            )
            exec_sql(
                "INSERT INTO settings(key, value) VALUES('allow_placeholder_bets', ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (str(bool(allow_ph)).lower(),),
            )
            if re.match(r"^\d{2}:\d{2}$", default_time.strip()):
                exec_sql(
                    "INSERT INTO settings(key, value) VALUES('default_kickoff_time', ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    (default_time.strip(),),
                )
            st.success("Definições guardadas ✅")
            st.cache_data.clear()
            st.rerun()

        st.divider()
        st.markdown("### Editar kickoff por jogo")
        mid = st.selectbox(
            "Jogo",
            matches_df["id"].tolist(),
            format_func=lambda x: format_match_label(matches_df[matches_df["id"] == x].iloc[0]),
            key="kick_mid",
        )
        row = matches_df[matches_df["id"] == mid].iloc[0]
        current = match_kickoff_dt(row)

        new_date = st.date_input("Data", value=current.date())
        new_time = st.time_input("Hora", value=current.time())

        if st.button("💾 Atualizar kickoff"):
            new_kd = datetime.combine(new_date, new_time).strftime("%Y-%m-%d %H:%M")
            exec_sql(
                "UPDATE matches SET match_date=?, kickoff_dt=? WHERE id=?",
                (new_date.strftime("%Y-%m-%d"), new_kd, int(mid)),
            )
            st.success("Kickoff atualizado ✅")
            st.cache_data.clear()
            st.rerun()

        st.divider()
        st.markdown("### Sync FIFA (best-effort)")
        st.caption("Isto tenta ler horários do site da FIFA, mas pode falhar se a página mudar. Se falhar, edita manualmente.")
        if st.button("🔄 Tentar sincronizar"):
            ok, msg = fifa_sync_best_effort()
            if ok:
                st.success(msg)
            else:
                st.warning(msg)

    with t3:
        st.subheader("PINs")
        p = query_df("SELECT id, name, team_name, pin_hash FROM participants ORDER BY name")
        sel = st.selectbox("Participante", p["id"].tolist(), format_func=lambda pid: p[p["id"] == pid]["name"].iloc[0])
        has_pin = p[p["id"] == sel]["pin_hash"].iloc[0]
        st.info("PIN definido ✅" if (has_pin and str(has_pin).strip()) else "Sem PIN")

        new_pin = st.text_input("Novo PIN (4-10 dígitos)", type="password")
        if st.button("💾 Guardar PIN"):
            if not re.match(r"^\d{4,10}$", new_pin.strip()):
                st.error("PIN inválido. Usa 4 a 10 dígitos.")
            else:
                set_pin(int(sel), new_pin.strip())
                st.success("PIN guardado ✅")
                st.cache_data.clear()
                st.rerun()

        if st.button("🧹 Remover PIN"):
            exec_sql("UPDATE participants SET pin_hash=NULL, pin_salt=NULL WHERE id=?", (int(sel),))
            st.success("PIN removido ✅")
            st.cache_data.clear()
            st.rerun()

    with t4:
        st.subheader("Regras")
        rules_df = query_df("SELECT condition AS Condicao, points AS Pontos FROM rules ORDER BY condition")
        st.dataframe(rules_df, use_container_width=True)

        cond = st.selectbox("Condição", rules_df["Condicao"].tolist())
        current_pts = int(rules_df[rules_df["Condicao"] == cond]["Pontos"].iloc[0])
        pts = st.number_input("Pontos", min_value=0, max_value=100, value=current_pts)

        if st.button("💾 Atualizar regra"):
            exec_sql(
                "INSERT INTO rules(condition, points) VALUES(?, ?) ON CONFLICT(condition) DO UPDATE SET points=excluded.points",
                (cond, int(pts)),
            )
            st.success("Regra atualizada ✅")
            st.cache_data.clear()
            st.rerun()

    with t5:
        st.subheader("Backup")
        if st.button("📦 Gerar backup Excel"):
            out = export_backup_to_excel()
            st.success(f"Backup gerado: {out}")
            with open(out, "rb") as f:
                st.download_button("⬇️ Descarregar backup_export.xlsx", f, file_name="backup_export.xlsx")


# =========================
# PAGE: RANKING
# =========================
elif menu == "Ranking":
    st.title("🏆 Ranking")

    res_ok = results_df.dropna(subset=["goals_a", "goals_b"]).copy()
    if res_ok.empty:
        st.info("Ainda não há resultados completos.")
        st.stop()

    b = bets_df.merge(res_ok, left_on="match_id", right_on="match_id", how="inner", suffixes=("_bet", "_res"))
    if b.empty:
        st.info("Ainda não há apostas para jogos com resultado.")
        st.stop()

    rules = get_rules_dict()
    b["pontos"] = b.apply(lambda r: calc_points(r["goals_a_bet"], r["goals_b_bet"], r["goals_a_res"], r["goals_b_res"], rules), axis=1)
    b["exato"] = ((b["goals_a_bet"] == b["goals_a_res"]) & (b["goals_b_bet"] == b["goals_b_res"])).astype(int)
    b["vencedor"] = (
        b.apply(lambda r: match_sign(int(r["goals_a_bet"]), int(r["goals_b_bet"])), axis=1)
        == b.apply(lambda r: match_sign(int(r["goals_a_res"]), int(r["goals_b_res"])), axis=1)
    ).astype(int)

    part = query_df("SELECT id, name, team_name FROM participants")
    b = b.merge(part, left_on="participant_id", right_on="id", how="left")

    rank = b.groupby(["participant_id", "name", "team_name"], as_index=False).agg(
        Pontos=("pontos", "sum"),
        Exatos=("exato", "sum"),
        Vencedores=("vencedor", "sum"),
        Jogos=("match_id", "count"),
    )
    rank = rank.sort_values(["Pontos", "Exatos", "Vencedores", "name"], ascending=[False, False, False, True])
    rank.insert(0, "Posição", range(1, len(rank) + 1))

    st.subheader("📌 Ranking geral")
    st.dataframe(rank, use_container_width=True)

    with st.expander("🔎 Detalhe por jogo"):
        m = matches_df[["id", "match_date", "phase", "city", "team_a", "team_b"]].copy()
        b2 = b.merge(m, left_on="match_id", right_on="id", how="left", suffixes=("", "_m"))
        det = b2[[
            "name", "team_name", "match_id", "match_date", "phase", "team_a", "team_b",
            "goals_a_bet", "goals_b_bet", "goals_a_res", "goals_b_res", "pontos"
        ]].rename(columns={
            "name": "Participante",
            "team_name": "Equipa",
            "match_id": "ID_Jogo",
            "match_date": "Data",
            "phase": "Fase",
            "team_a": "Equipa_A",
            "team_b": "Equipa_B",
            "goals_a_bet": "Aposta_A",
            "goals_b_bet": "Aposta_B",
            "goals_a_res": "Real_A",
            "goals_b_res": "Real_B",
            "pontos": "Pontos",
        }).sort_values(["Data", "ID_Jogo", "Participante"])
        st.dataframe(det, use_container_width=True)

    st.divider()
    st.subheader("ℹ️ Regras em vigor")
    st.write(rules)


# =========================
# PAGE: USER SETTINGS
# =========================
elif menu == "Definições":
    st.title("⚙️ Definições")

    st.subheader("O meu perfil")
    st.write(f"**Nome:** {user_name}")
    st.write(f"**Equipa:** {team_name}")

    st.divider()
    st.subheader("PIN (opcional)")

    if needs_pin(user_id):
        st.success("Tens PIN definido.")
        if st.button("Remover PIN"):
            exec_sql("UPDATE participants SET pin_hash=NULL, pin_salt=NULL WHERE id=?", (int(user_id),))
            st.success("PIN removido ✅")
            st.cache_data.clear()
            st.rerun()
    else:
        st.info("Não tens PIN. Podes criar um (4-10 dígitos).")
        p = st.text_input("Novo PIN", type="password")
        if st.button("Guardar PIN"):
            if not re.match(r"^\d{4,10}$", p.strip()):
                st.error("PIN inválido. Usa 4 a 10 dígitos.")
            else:
                set_pin(int(user_id), p.strip())
                st.success("PIN guardado ✅")
                st.cache_data.clear()
                st.rerun()

    st.divider()
    st.markdown("""
**Dicas:**
- As apostas fecham automaticamente X minutos antes do kickoff (Admin).\
- Jogos com equipas por definir (placeholders) podem ser permitidos/bloqueados (Admin).\
- Podes exportar backup para Excel (Admin).
""")