import base64
import io
import os
from datetime import date, datetime
import openpyxl
import streamlit as st
from supabase import create_client, ClientOptions

# --- CONFIGURAZIONE MOBILE ---
st.set_page_config(page_title="Ore Atletica", page_icon="icona.png", layout="centered")

def applica_sfondo(file_img="sfondo.png"):
    bg_css = "background-color: #0f172a;"
    if os.path.exists(file_img):
        with open(file_img, "rb") as f:
            b64 = base64.b64encode(f.read()).decode()
        ext = "png" if file_img.lower().endswith(".png") else "jpeg"
        bg_css = f"""
            background-color: #0f172a;
            background-image: linear-gradient(rgba(15, 23, 42, 0.75), rgba(15, 23, 42, 0.85)),
                              url("data:image/{ext};base64,{b64}");
            background-size: cover;
            background-position: center;
            background-attachment: fixed;
        """
    st.markdown(f"""
    <style>
    .stApp {{ {bg_css} color: #f8fafc !important; }}
    [data-testid="stHeader"] {{ background: transparent !important; }}
    h1, h2, h3 {{
        color: #ffffff !important;
        text-shadow: 0 2px 6px rgba(0, 0, 0, 0.75);
    }}
    label, p, span, div[data-testid="stCaptionContainer"] {{
        color: #f1f5f9 !important;
    }}
    button[data-baseweb="tab"] p {{
        color: #f8fafc !important;
        font-weight: 600;
    }}
    div[data-testid="stVerticalBlockBorderWrapper"],
    div[data-testid="stForm"] {{
        background-color: rgba(15, 23, 42, 0.75) !important;
        backdrop-filter: blur(8px);
        border: 1px solid rgba(148, 163, 184, 0.25) !important;
        border-radius: 12px !important;
        padding: 1rem;
    }}
    .stButton > button, .stDownloadButton > button {{
        height: 3.2em;
        font-weight: 600;
        border-radius: 10px;
    }}
    div[data-testid="stMetricValue"] {{ font-size: 1.8rem; color: #ffffff !important; }}
    </style>
    """, unsafe_allow_html=True)

applica_sfondo("sfondo.png")


# --- CONNESSIONE SUPABASE (SCHEMA 'atletica') ---
@st.cache_resource
def init_supabase():
    opts = ClientOptions(schema="atletica")
    return create_client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_KEY"], options=opts)

supabase = init_supabase()

# --- ACCESSO MULTI-ALLENATORE ---
if "coach" not in st.session_state:
    st.session_state.coach = None

if not st.session_state.coach:
    st.title("🔒 Accesso Tecnici")
    with st.form("login_coach"):
        nome_in = st.text_input("Nome Utente").strip().lower()
        pin_in = st.text_input("PIN (4 cifre)", type="password", max_chars=4).strip()
        if st.form_submit_button("ENTRA", type="primary", use_container_width=True):
            res = supabase.table("allenatori").select("*").eq("nome", nome_in).eq("attivo", True).execute()
            if res.data and str(res.data[0]["pin"]).strip() == pin_in:
                st.session_state.coach = res.data[0]
                st.rerun()
            else:
                st.error("Utente non trovato, disattivato o PIN errato.")
    st.stop()

coach = st.session_state.coach
coach_id = coach["id"]
# --- FUNZIONI DATABASE ISOLATE PER ALLENATORE ---
def get_allenamento_by_data(data_scelta):
    res = supabase.table("allenamenti").select("*").eq("allenatore_id", coach_id).eq("data", str(data_scelta)).execute()
    return res.data[0] if res.data else None

def salva_allenamento(data_scelta, ore):
    dati = {"allenatore_id": coach_id, "data": str(data_scelta), "ore": float(ore)}
    supabase.table("allenamenti").upsert(dati, on_conflict="allenatore_id,data").execute()

def elimina_allenamento(data_scelta):
    supabase.table("allenamenti").delete().eq("allenatore_id", coach_id).eq("data", str(data_scelta)).execute()

def get_allenamenti_anno(anno):
    res = (
        supabase.table("allenamenti")
        .select("*")
        .eq("allenatore_id", coach_id)
        .gte("data", f"{anno}-01-01")
        .lte("data", f"{anno}-12-31")
        .execute()
    )
    return res.data

def aggiorna_profilo_coach(nuovo_nome_comp, nuova_tariffa, nuovo_pin):
    dati = {"nome_completo": nuovo_nome_comp, "tariffa_oraria": float(nuova_tariffa), "pin": nuovo_pin}
    res = supabase.table("allenatori").update(dati).eq("id", coach_id).execute()
    if res.data:
        st.session_state.coach = res.data[0]

def get_iban_list():
    res = supabase.table("conti_iban").select("*").eq("allenatore_id", coach_id).order("id").execute()
    return res.data

def aggiungi_iban(etichetta, iban):
    supabase.table("conti_iban").insert({"allenatore_id": coach_id, "etichetta": etichetta, "iban": iban}).execute()

def elimina_iban(id_iban):
    supabase.table("conti_iban").delete().eq("id", id_iban).eq("allenatore_id", coach_id).execute()

# --- COMPILAZIONE EXCEL ---
def genera_excel(dati_anno):
    wb = openpyxl.load_workbook("template.xlsx")
    ws = wb.active

    for m in range(1, 13):
        col = 8 + (m - 1) * 5
        for r in range(4, 35):
            ws.cell(row=r, column=col).value = None

    for row in dati_anno:
        dt = datetime.strptime(row["data"], "%Y-%m-%d")
        colonna_ore = 8 + (dt.month - 1) * 5
        riga_giorno = 3 + dt.day
        ws.cell(row=riga_giorno, column=colonna_ore).value = float(row["ore"])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# --- INTERFACCIA A 3 SCHERMATE ---
st.caption(f"👤 Tecnico connesso: **{coach['nome_completo']}** ({coach['ruolo']})")

nomi_mesi = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno",
             "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"]

tab1, tab2, tab3 = st.tabs(["➕ Segna Ore", "📥 Fine Mese", "⚙️ Manutenzione"])

# ==========================================
# SCHERMATA 1: INSERIMENTO QUOTIDIANO SECCO
# ==========================================
with tab1:
    st.subheader("Registra Allenamento")
    data_scelta = st.date_input("Giorno / Mese / Anno", value=date.today(), format="DD/MM/YYYY")
    ore_inserite = st.number_input("Ore svolte (± 30 min)", min_value=0.5, max_value=12.0, value=2.0, step=0.5)

    esistente = get_allenamento_by_data(data_scelta)

    if esistente:
        st.warning(f"⚠️ Per il **{data_scelta.strftime('%d/%m/%Y')}** risultano già registrate **{esistente['ore']} ore**.")
        c1, c2 = st.columns(2)
        if c1.button("✏️ Modifica con nuove ore", type="primary", use_container_width=True):
            salva_allenamento(data_scelta, ore_inserite)
            st.success(f"Aggiornato a {ore_inserite} ore!")
            st.rerun()
        if c2.button("🗑️ Elimina registrazione", use_container_width=True):
            elimina_allenamento(data_scelta)
            st.info("Registrazione eliminata.")
            st.rerun()
    else:
        if st.button("💾 SALVA", type="primary", use_container_width=True):
            salva_allenamento(data_scelta, ore_inserite)
            st.success(f"✅ Salvate {ore_inserite} ore il {data_scelta.strftime('%d/%m/%Y')}")
# ==========================================
# SCHERMATA 2: DOWNLOAD EXCEL E TESTO MAIL
# ==========================================
with tab2:
    st.subheader("Chiusura Mensile")
    oggi = date.today()
    mese_default = oggi.month - 1 if (oggi.day <= 10 and oggi.month > 1) else (12 if oggi.day <= 10 else oggi.month)
    anno_default = oggi.year - 1 if (oggi.day <= 10 and oggi.month == 1) else oggi.year

    mese_sel = st.selectbox("Mese di riferimento", range(1, 13), index=mese_default - 1, format_func=lambda x: nomi_mesi[x - 1])
    anno_sel = st.number_input("Anno", min_value=2024, max_value=2035, value=anno_default)

    dati_anno = get_allenamenti_anno(anno_sel)
    lista_iban = get_iban_list()

    ore_mese = sum(float(r["ore"]) for r in dati_anno if datetime.strptime(r["data"], "%Y-%m-%d").month == mese_sel)
    tariffa_attuale = float(coach["tariffa_oraria"])
    compenso = ore_mese * tariffa_attuale

    c1, c2 = st.columns(2)
    c1.metric("Ore Totali", f"{ore_mese:.1f} h")
    c2.metric("Compenso", f"€ {compenso:.2f}")

    if tariffa_attuale <= 0:
        st.warning("⚠️ Imposta la tua tariffa oraria nella scheda **⚙️ Manutenzione** per calcolare il compenso.")


    st.divider()

    iban_scelto_str = ""
    if lista_iban:
        opzioni_iban = {f"{item['etichetta']} ({item['iban']})": item['iban'] for item in lista_iban}
        scelta_label = st.selectbox("Conto IBAN per l'accredito", list(opzioni_iban.keys()))
        iban_scelto_str = opzioni_iban[scelta_label]
    else:
        st.warning("Nessun IBAN salvato. Aggiungine uno nella scheda Manutenzione.")

    nome_pulito = coach["nome_completo"].strip().replace(" ", "_")
    nome_file = f"Monte_Ore_{nome_pulito}_{nomi_mesi[mese_sel - 1]}_{anno_sel}.xlsx"
    excel_file = genera_excel(dati_anno)

    st.download_button(
        label="📥 SCARICA EXCEL COMPILATO (.XLSX)",
        data=excel_file,
        file_name=nome_file,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    nota_iban = f"\n\nSi prega di effettuare il bonifico sul seguente IBAN:\n{iban_scelto_str}" if iban_scelto_str else ""
    corpo_mail = (
        f"Buongiorno,\n\n"
        f"in allegato trasmetto il foglio monte ore di {coach['nome_completo']} aggiornato a "
        f"{nomi_mesi[mese_sel - 1]} {anno_sel} (Totale mese: {ore_mese:.1f} ore).{nota_iban}\n\n"
        f"Cordiali saluti,\n{coach['nome_completo']}"
    )

    with st.expander("📋 Testo pronto da copiare per Mail / WhatsApp"):
        st.code(corpo_mail, language=None)

# ==========================================
# SCHERMATA 3: PROFILO, IBAN E ADMIN
# ==========================================
with tab3:
    st.subheader("Il Mio Profilo")
    nuovo_nome_comp = st.text_input("Nome e Cognome (per il file Excel)", value=coach["nome_completo"])
    nuova_tariffa = st.number_input("La mia Tariffa Oraria (€)", min_value=0.0, max_value=200.0, value=float(coach["tariffa_oraria"]), step=0.5)
    nuovo_pin = st.text_input("Il mio PIN (4 cifre)", value=str(coach["pin"]), max_chars=4, type="password")

    if st.button("💾 SALVA PROFILO", type="primary", use_container_width=True):
        if len(nuovo_pin.strip()) == 4 and nuovo_pin.strip().isdigit() and nuovo_nome_comp.strip():
            aggiorna_profilo_coach(nuovo_nome_comp.strip(), nuova_tariffa, nuovo_pin.strip())
            st.success("Profilo aggiornato!")
            st.rerun()
        else:
            st.error("Inserisci Nome/Cognome e un PIN numerico di 4 cifre.")

    st.divider()
    st.subheader("I Miei Conti IBAN")

    with st.form("nuovo_iban_form", clear_on_submit=True):
        etichetta_in = st.text_input("Nome Conto (es. Intesa, Revolut, Poste)")
        iban_in = st.text_input("Codice IBAN (es. IT60X0542811101000000123456)")
        if st.form_submit_button("➕ AGGIUNGI IBAN", use_container_width=True):
            if etichetta_in and iban_in:
                aggiungi_iban(etichetta_in.strip(), iban_in.strip().upper())
                st.success("IBAN aggiunto alla lista!")
                st.rerun()
            else:
                st.error("Compila entrambi i campi.")

    conti = get_iban_list()
    if conti:
        for c in conti:
            with st.container(border=True):
                st.markdown(f"**{c['etichetta']}**\n\n`{c['iban']}`")
                if st.button("🗑️ Rimuovi", key=f"del_iban_{c['id']}", use_container_width=True):
                    elimina_iban(c["id"])
                    st.rerun()

    if coach["ruolo"] == "ADMIN":
        st.divider()
        st.subheader("👥 Gestione Colleghi Allenatori (Admin)")
        with st.form("nuovo_coach_form", clear_on_submit=True):
            c_user = st.text_input("Username login (es. marco)").strip().lower()
            c_full = st.text_input("Nome e Cognome (es. Marco Rossi)").strip()
            c_pin = st.text_input("PIN iniziale (4 cifre)", value="1234", max_chars=4).strip()
            if st.form_submit_button("➕ CREA PROFILO COLLEGA", use_container_width=True):
                if c_user and c_full and len(c_pin) == 4 and c_pin.isdigit():
                    try:
                        supabase.table("allenatori").insert({
                            "nome": c_user, "nome_completo": c_full, "pin": c_pin,
                            "tariffa_oraria": 0.0, "ruolo": "COACH", "attivo": True
                        }).execute()
                        st.success(f"✅ Creato collega {c_full} (login: {c_user}, PIN: {c_pin})")
                        st.rerun()
                    except Exception:
                        st.error("Username già esistente.")
                else:
                    st.error("Compila tutti i campi con un PIN di 4 numeri.")

        tutti_coach = supabase.table("allenatori").select("*").order("id").execute().data
        for tc in tutti_coach:
            if tc["id"] != coach_id:
                with st.container(border=True):
                    stato_lbl = "🟢 Attivo" if tc["attivo"] else "🔴 Disattivato"
                    st.markdown(f"**{tc['nome_completo']}** (`{tc['nome']}`) — PIN: `{tc['pin']}` — {stato_lbl}")
                    col_a, col_b = st.columns(2)
                    if col_a.button("🔄 Attiva / Disattiva", key=f"tog_c_{tc['id']}", use_container_width=True):
                        supabase.table("allenatori").update({"attivo": not tc["attivo"]}).eq("id", tc["id"]).execute()
                        st.rerun()
                    if col_b.button("🗑️ Elimina", key=f"del_c_{tc['id']}", use_container_width=True):
                        supabase.table("allenamenti").delete().eq("allenatore_id", tc["id"]).execute()
                        supabase.table("conti_iban").delete().eq("allenatore_id", tc["id"]).execute()
                        supabase.table("allenatori").delete().eq("id", tc["id"]).execute()
                        st.rerun()

st.divider()
if st.button("🔒 ESCI / BLOCCA APP", use_container_width=True):
    st.session_state.coach = None
    st.rerun()
