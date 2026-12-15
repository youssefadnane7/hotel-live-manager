
import streamlit as st
import pandas as pd
import time
import re
import unicodedata

from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from openpyxl import load_workbook
from io import BytesIO
from pathlib import Path
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo
from html import escape


# ==================================================
# PAGE CONFIGURATION
# ==================================================

st.set_page_config(
    page_title="Stay Inn - Live Manager",
    page_icon="🏨",
    layout="wide"
)

GOLD = "#D9B944"
GREEN = "#22C55E"
RED = "#EF4444"
ORANGE = "#F59E0B"
GRAY = "#94A3B8"

TIMEZONE = ZoneInfo("Africa/Casablanca")

FILE_ID = "13bGswYVx4IsI_dOd4aTHK3f6BtIYrufc"

MONTH_START = date(2026, 12, 1)
MONTH_END = date(2026, 12, 31)

COLORS = {
    "Disponible": GREEN,
    "Occupée": RED,
    "Réservée": ORANGE
}

FLOORS = [
    "RC",
    "01 ER ETAGE",
    "02 ER ETAGE"
]

EXPECTED_COUNTS = {"RC": 6, "01 ER ETAGE": 12, "02 ER ETAGE": 12}

# ==================================================
# CUSTOM CSS
# ==================================================

st.html("""
<style>

.stApp {
    background-color: #0D1117;
    color: #F1F5F9;
}

.block-container {
    padding-top: 2rem;
    padding-bottom: 2rem;
}

.hotel-title {
    color: #D9B944;
    font-size: 32px;
    font-weight: 800;
    letter-spacing: 2px;
}

.hotel-subtitle {
    color: #94A3B8;
    font-size: 14px;
    letter-spacing: 2px;
    margin-bottom: 25px;
}

.kpi-grid {
    display: grid;
    grid-template-columns: repeat(5, minmax(0, 1fr));
    gap: 12px;
    margin-bottom: 20px;
}

.kpi-card {
    background: #161B22;
    border: 1px solid #30363D;
    border-radius: 14px;
    padding: 20px;
}

.kpi-title {
    color: #CBD5E1;
    font-size: 14px;
    margin-bottom: 10px;
}

.kpi-value {
    font-size: 34px;
    font-weight: 800;
}

.floor-title {
    color: #D9B944;
    font-size: 19px;
    font-weight: 700;
    margin-top: 15px;
    margin-bottom: 12px;
}

.room-grid {
    display: grid;
    grid-template-columns: repeat(6, minmax(0, 1fr));
    gap: 12px;
    margin-bottom: 20px;
}

.room-card {
    padding: 16px 5px;
    border-radius: 10px;
    text-align: center;
    min-height: 105px;
    transition: transform 0.2s ease;
}

.room-card:hover {
    transform: translateY(-3px);
}

.room-icon {
    font-size: 25px;
    line-height: 30px;
}

.room-number {
    font-size: 17px;
    font-weight: 800;
    margin-top: 6px;
}

.room-status {
    font-size: 12px;
    margin-top: 5px;
}

.legend {
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 30px;
    flex-wrap: wrap;
    font-size: 14px;
    font-weight: 600;
    padding: 15px;
    background: #161B22;
    border: 1px solid #30363D;
    border-radius: 10px;
    margin-top: 10px;
    margin-bottom: 20px;
}

@media (max-width: 768px) {

    .room-grid {
        grid-template-columns: repeat(3, minmax(0, 1fr));
    }

    .kpi-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
    }

    .kpi-value {
        font-size: 28px;
    }

    .kpi-card {
        padding: 12px;
    }

    .room-number {
        font-size: 14px;
    }

    .hotel-title {
        font-size: 25px;
    }

    .legend {
        gap: 15px;
    }
}

</style>
""")


# ==================================================
# GOOGLE DRIVE CONNECTION
# ==================================================

SCOPES = [
    "https://www.googleapis.com/auth/drive.readonly"
]


@st.cache_resource(scope="session")
def connect_drive():

    credentials_path = (
        Path(__file__).parent / "credentials.json"
    )

    # Local computer
    if credentials_path.exists():

        credentials = Credentials.from_service_account_file(
            credentials_path,
            scopes=SCOPES
        )

    # Streamlit Cloud
    else:

        credentials = Credentials.from_service_account_info(
            dict(st.secrets["gcp_service_account"]),
            scopes=SCOPES
        )

    return build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False
    )


# ==================================================
# CHECK GOOGLE DRIVE FILE VERSION
# ==================================================

def get_file_version():

    drive_service = connect_drive()

    metadata = drive_service.files().get(
        fileId=FILE_ID,
        fields="version",
        supportsAllDrives=True
    ).execute()

    return metadata["version"]


# ==================================================
# DOWNLOAD EXCEL ONLY WHEN MODIFIED
# ==================================================

@st.cache_data(
    max_entries=2,
    show_spinner=False
)
def download_excel(file_id, version):

    drive_service = connect_drive()

    file_content = drive_service.files().get_media(
        fileId=file_id,
        supportsAllDrives=True
    ).execute()

    return file_content


# ==================================================
# OPTIMIZED WORKSHEET READING
# ==================================================

@st.cache_data(
    max_entries=62,
    show_spinner=False
)
def read_worksheet(file_id, version, day):

    file_content = download_excel(
        file_id,
        version
    )

    # Open Excel in optimized read-only mode
    workbook = load_workbook(
        BytesIO(file_content),
        read_only=True,
        data_only=True,
        keep_links=False
    )

    try:

        sheet_name = str(day).zfill(2)

        if sheet_name not in workbook.sheetnames:

            raise ValueError(
                f"La feuille {sheet_name} est introuvable."
            )

        # Read ONLY the selected day
        worksheet = workbook[sheet_name]

        data = []

        # Read only columns A to L
        for row in worksheet.iter_rows(
             min_row=1,
             max_row=120,
             max_col=12,
             values_only=True
        ):

            data.append([
                "" if value is None else str(value)
                for value in row
            ])

        return data

    finally:

        workbook.close()


# ==================================================
# GET LATEST DATA
# ==================================================

def get_sheet_data(day):

    start = time.perf_counter()

    version = get_file_version()

    metadata_time = time.perf_counter() - start

    start = time.perf_counter()

    download_excel(FILE_ID, version)

    download_time = time.perf_counter() - start

    start = time.perf_counter()

    data = read_worksheet(
        FILE_ID,
        version,
        day
    )

    reading_time = time.perf_counter() - start

    print(f"Metadata : {metadata_time:.2f}s")
    print(f"Download : {download_time:.2f}s")
    print(f"Reading  : {reading_time:.2f}s")

    return data

# ==================================================
# FLOOR CLASSIFICATION
# ==================================================

def clean_text(value):
    if value is None or pd.isna(value):
        return ""
    value = unicodedata.normalize("NFKC", str(value))
    return "".join(c for c in value if unicodedata.category(c) != "Cf").strip()


def normalize_room(value):
    value = re.sub(r"\s+", "", clean_text(value))
    parts = value.split("/")
    if len(parts) not in (1, 2):
        return ""
    result = []
    for part in parts:
        if not re.fullmatch(r"[0-9]+(?:[.,]0+)?", part):
            return ""
        result.append(str(int(re.split(r"[.,]", part)[0])))
    return "/".join(result)


def get_etage(chambre):
    chambre = normalize_room(chambre)
    if not chambre:
        return None
    number = int(chambre.split("/")[0])
    if 1 <= number <= 6:
        return "RC"
    if 100 <= number <= 199:
        return "01 ER ETAGE"
    if 200 <= number <= 299:
        return "02 ER ETAGE"
    return None


def get_statut(row):
    nom = clean_text(row.get("NOM CLIENTS"))
    reglement = clean_text(row.get("REGLEMENT DU JOUR")).upper()
    if "RESA" in reglement:
        return "Réservée"
    return "Occupée" if nom else "Disponible"


def clean_data(data, selected_date=None):
    df = pd.DataFrame(data)
    if df.shape[0] < 7 or df.shape[1] < 12:
        raise ValueError("Structure de la feuille incorrecte.")
    df = df.iloc[6:, :12].reset_index(drop=True)
    df.columns = [re.sub(r"\s+", " ", clean_text(v)).upper() for v in df.iloc[0]]
    df = df.iloc[1:].copy()
    for col in ["N° CHBRE", "NOM CLIENTS", "REGLEMENT DU JOUR"]:
        if col not in df.columns:
            raise ValueError(f"Colonne introuvable : {col}")
    df = df.apply(lambda col: col.map(clean_text))
    # Normalize BEFORE filtering, including numeric Excel values like 1.0.
    df["N° CHBRE"] = df["N° CHBRE"].map(normalize_room)
    df.insert(1, "ETAGE", df["N° CHBRE"].map(get_etage))
    df = df[df["ETAGE"].notna()].copy()
    df["STATUT"] = df.apply(get_statut, axis=1) if not df.empty else pd.Series(dtype=str)
    return df.reset_index(drop=True)


def validate_rooms(df):
    # Keep actual source rooms only; never fabricate missing rooms.
    # Preserve source order; duplicate IDs favor reservation, then occupancy.
    priority = {"Disponible": 0, "Occupée": 1, "Réservée": 2}
    ranked = df.assign(_priority=df["STATUT"].map(priority))
    ranked = ranked.sort_values("_priority", ascending=False, kind="stable")
    return ranked.drop_duplicates("N° CHBRE").sort_index().drop(columns="_priority").reset_index(drop=True)


# ==================================================
# KPI CARD
# ==================================================

def kpi_card(title, value, color):

    return f"""
    <div class="kpi-card">
        <div class="kpi-title">
            {escape(str(title))}
        </div>

        <div class="kpi-value"
             style="color:{color}">
            {escape(str(value))}
        </div>
    </div>
    """


# ==================================================
# ROOM CARD
# ==================================================

def room_card(chambre, statut):

    color = COLORS.get(statut, GRAY)

    chambre = escape(str(chambre))
    statut = escape(str(statut))

    return f"""
    <div class="room-card"
         style="
            background:{color}12;
            border:1px solid {color}55;
            color:{color};
         ">

        <div class="room-icon">
            🛏
        </div>

        <div class="room-number">
            {chambre}
        </div>

        <div class="room-status">
            {statut}
        </div>

    </div>
    """


# ==================================================
# DASHBOARD HEADER
# ==================================================

st.html("""
<div class="hotel-title">
    STAY INN HOTEL
</div>

<div class="hotel-subtitle">
    LIVE ROOM MANAGEMENT
</div>
""")


# ==================================================
# DATE NAVIGATION
# ==================================================

today = datetime.now(TIMEZONE).date()

tomorrow = today + timedelta(days=1)


def valid_date(value):

    return min(
        max(value, MONTH_START),
        MONTH_END
    )


if "hotel_date" not in st.session_state:

    st.session_state.hotel_date = valid_date(today)


def select_today():

    st.session_state.hotel_date = today


def select_tomorrow():

    st.session_state.hotel_date = tomorrow


nav1, nav2, nav3 = st.columns([1, 1, 2])

with nav1:

    st.button(
        "📅 Aujourd'hui",
        on_click=select_today,
        use_container_width=True,
        disabled=not (
            MONTH_START <= today <= MONTH_END
        )
    )

with nav2:

    st.button(
        "📆 Demain",
        on_click=select_tomorrow,
        use_container_width=True,
        disabled=not (
            MONTH_START <= tomorrow <= MONTH_END
        )
    )

with nav3:

    selected_date = st.date_input(
        "Sélectionner une date",
        key="hotel_date",
        min_value=MONTH_START,
        max_value=MONTH_END,
        format="DD/MM/YYYY"
    )


day = selected_date.strftime("%d")


if selected_date == today:

    st.subheader(
        f"Aujourd'hui — {selected_date:%d/%m/%Y}"
    )

elif selected_date == tomorrow:

    st.subheader(
        f"Demain — {selected_date:%d/%m/%Y}"
    )

else:

    st.subheader(
        f"Situation du {selected_date:%d/%m/%Y}"
    )


# ==================================================
# LIVE DASHBOARD
# ==================================================

@st.fragment(run_every="15s")
def live_dashboard():

    try:

        # ==========================================
        # FAST DATA LOADING
        # ==========================================

        start_time = time.perf_counter()

        with st.spinner(
            "Chargement des chambres..."
        ):

            # Load selected day only
            data = get_sheet_data(day)

            raw_df = clean_data(
                data,
                selected_date
            )

            df = validate_rooms(raw_df)

        loading_time = (
            time.perf_counter() - start_time
        )

        # ==========================================
        # CONNECTION STATUS
        # ==========================================

        st.caption(
            "🟢 Connecté à Google Drive"
            " | Dernière actualisation : "
            + datetime.now(TIMEZONE).strftime(
                "%H:%M:%S"
            )
            + f" | Chargement : {loading_time:.2f}s"
        )

        # ==========================================
        # KPI CALCULATIONS
        # ==========================================

        total = len(df)

        disponibles = int(
            (df["STATUT"] == "Disponible").sum()
        )

        occupees = int(
            (df["STATUT"] == "Occupée").sum()
        )

        reservees = int(
            (df["STATUT"] == "Réservée").sum()
        )

        taux = (
            (occupees + reservees) / total * 100
            if total > 0 else 0
        )

        # ==========================================
        # DISPLAY KPIs
        # ==========================================

        kpis = "".join([

            kpi_card(
                "Total chambres",
                total,
                GOLD
            ),

            kpi_card(
                "Disponibles",
                disponibles,
                GREEN
            ),

            kpi_card(
                "Occupées",
                occupees,
                RED
            ),

            kpi_card(
                "Réservées",
                reservees,
                ORANGE
            ),

            kpi_card(
                "Taux occupées / réservées",
                f"{taux:.1f}%",
                GOLD
            )

        ])

        st.html(
            f'<div class="kpi-grid">{kpis}</div>'
        )

        # ==========================================
        # DATA QUALITY CHECK
        # ==========================================

        for floor, expected in EXPECTED_COUNTS.items():
            actual = int((df["ETAGE"] == floor).sum())
            if actual != expected:
                st.warning(f"{floor} : {actual} chambre(s) détectée(s) sur {expected} attendues. Vérifiez la feuille source avant de confirmer une disponibilité.")
        duplicates = raw_df.loc[raw_df["N° CHBRE"].duplicated(keep=False), "N° CHBRE"].unique()
        if len(duplicates):
            st.warning("Numéros en double : " + ", ".join(duplicates))

        # ==========================================
        # OCCUPANCY BAR
        # ==========================================

        st.markdown(
            "#### Répartition des chambres"
        )

        if total > 0:

            st.html(f"""
            <div style="
                display:flex;
                height:12px;
                border-radius:10px;
                overflow:hidden;
                background:#30363D;
                margin-bottom:15px;
            ">

                <div style="
                    width:{disponibles/total*100}%;
                    background:{GREEN};
                "></div>

                <div style="
                    width:{occupees/total*100}%;
                    background:{RED};
                "></div>

                <div style="
                    width:{reservees/total*100}%;
                    background:{ORANGE};
                "></div>

            </div>
            """)

        st.divider()

        # ==========================================
        # FILTERS
        # ==========================================

        st.subheader("Plan des chambres")

        f1, f2 = st.columns(2)

        with f1:

            statut_filter = st.radio(
                "Disponibilité",
                [
                    "Toutes",
                    "Disponible",
                    "Occupée",
                    "Réservée"
                ],
                horizontal=True,
                key="room_status"
            )

        with f2:

            etage_filter = st.selectbox(
                "Étage",
                ["Tous les étages"] + FLOORS,
                key="room_floor"
            )

        filtered_df = df.copy()

        # Filter by status
        if statut_filter != "Toutes":

            filtered_df = filtered_df[
                filtered_df["STATUT"]
                == statut_filter
            ]

        # Filter by floor
        if etage_filter != "Tous les étages":

            filtered_df = filtered_df[
                filtered_df["ETAGE"]
                == etage_filter
            ]

        # ==========================================
        # ROOM VISUALIZATION
        # ==========================================

        for floor in FLOORS:

            if (
                etage_filter != "Tous les étages"
                and etage_filter != floor
            ):

                continue

            floor_df = filtered_df[
                filtered_df["ETAGE"] == floor
            ]

            all_floor_rooms = df[
                df["ETAGE"] == floor
            ]

            floor_available = int(
                (
                    all_floor_rooms["STATUT"]
                    == "Disponible"
                ).sum()
            )

            st.html(f"""
            <div class="floor-title">

                {floor}

                <span style="
                    color:{GREEN};
                    font-size:13px;
                    margin-left:15px;
                ">
                    {floor_available} disponible(s)
                </span>

            </div>
            """)

            if floor_df.empty:

                st.caption(
                    "Aucune chambre pour ce filtre."
                )

                continue

            cards = "".join(

                room_card(
                    row["N° CHBRE"],
                    row["STATUT"]
                )

                for _, row in floor_df.iterrows()

            )

            st.html(
                f'<div class="room-grid">{cards}</div>'
            )

        # ==========================================
        # LEGEND
        # ==========================================

        st.html(f"""
        <div class="legend">

            <span style="color:{GREEN}">
                ● Disponible
            </span>

            <span style="color:{RED}">
                ● Occupée
            </span>

            <span style="color:{ORANGE}">
                ● Réservée
            </span>

        </div>
        """)

        st.divider()

        # ==========================================
        # ROOM DETAILS
        # ==========================================

        st.subheader("Détails de la chambre")

        room_options = (
            filtered_df["N° CHBRE"].tolist()
        )

        if room_options:

            if (
                st.session_state.get("selected_room")
                not in room_options
            ):

                st.session_state.selected_room = (
                    room_options[0]
                )

            selected_room = st.selectbox(
                "Sélectionner une chambre",
                room_options,
                key="selected_room"
            )

            room = filtered_df[
                filtered_df["N° CHBRE"]
                == selected_room
            ].iloc[0]

            d1, d2, d3 = st.columns(3)

            d1.metric(
                "Chambre",
                room["N° CHBRE"]
            )

            d2.metric(
                "Étage",
                room["ETAGE"]
            )

            d3.metric(
                "Statut",
                room["STATUT"]
            )

            if room["STATUT"] == "Disponible":

                st.success(
                    "Cette chambre est sans client "
                    "pour la date sélectionnée."
                )

            else:

                st.write(
                    "Nom du client :",
                    room.get(
                        "NOM CLIENTS", ""
                    ) or "Non renseigné"
                )

                st.write(
                    "Date d'arrivée :",
                    room.get(
                        "DATE D'ARRIVEE", ""
                    )
                )

                st.write(
                    "Prix / Nuit :",
                    room.get(
                        "PRIX / NUITE", ""
                    )
                )

        else:

            st.info(
                "Aucune chambre à afficher."
            )

        # ==========================================
        # DETAILED TABLE
        # ==========================================

        with st.expander(
            "📋 Afficher la liste détaillée"
        ):

            def color_status(value):

                color = COLORS.get(
                    value,
                    GRAY
                )

                return (
                    f"color:{color};"
                    "font-weight:bold;"
                )

            styled_df = filtered_df.style.map(
                color_status,
                subset=["STATUT"]
            )

            st.dataframe(
                styled_df,
                use_container_width=True,
                hide_index=True
            )

        # ==========================================
        # FOOTER
        # ==========================================

        st.caption(
            "STAY INN HOTEL — Live Manager"
            " | Actualisation automatique toutes les 15 secondes."
        )

    except Exception as e:

        st.error(
            f"Erreur de chargement : {e}"
        )


# ==================================================
# START APPLICATION
# ==================================================

live_dashboard()
