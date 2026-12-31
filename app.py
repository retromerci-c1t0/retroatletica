import base64
import io
import os
import smtplib
from datetime import date, datetime
from email.message import EmailMessage
import openpyxl
import streamlit as st
from supabase import create_client, ClientOptions

# --- CONFIGURAZIONE MOBILE ---
st.set_page_config(page_title="Ore Atletica", page_icon="icona.png", layout="centered")

def applica_sfondo(file_img="sfondo.jpg"):
    if os.path.exists(file_img):
        with open(file_img, "rb") as f:
            b64 = base64.b64encode(f.read()).decode()
        ext = "png" if file_img.lower().endswith(".png") else "jpeg"
        st.markdown(f"""
        <style>
        .stApp {{
            background-image: linear-gradient(rgba(15, 23, 42, 0.72), rgba(15, 23, 42, 0.80)),
                              url("data:image/{ext};base64,{b64}");
            background-size: cover;
            background-position: center;
            background-attachment: fixed;
        }}
        [data-testid="stHeader"] {{ background: transparent !important; }}
        div[data-testid="stVerticalBlockBorderWrapper"] {{
            background-color: rgba(15, 23, 42, 0.65) !important;
            backdrop-filter: blur(6px);
            border-radius: 12px !important;
        }}
        .stButton > button {{ height: 3.2em; font-weight: 600; border-radius: 10px; }}
        div[data-testid="stMetricValue"] {{ font-size: 1.8rem; }}
        </style>
        """, unsafe_allow_html=True)
    else:
        st.markdown("""
        <style>
        .stButton > button { height: 3.2em; font-weight: 600; border-radius: 10px; }
        div[data-testid="stMetricValue"] { font-size: 1.8rem; }
        </style>
        """, unsafe_allow_html=True)

applica_sfondo("sfondo.png")


# --- ACCESSO RISERVATO ---
if "autenticato" not in st.session_state:
    st.session_state.autenticato = False

if not st.session_state.autenticato:
    st.title("🔒 Accesso")
    pwd = st.text_input("Password", type="password")
    if st.button("ENTRA", type="primary", use_container_width=True):
        if pwd == st.secrets["APP_PASSWORD"]:
            st.session_state.autenticato = True
            st.rerun()
        else:
            st.error("Password errata.")
    st.stop()

# --- CONNESSIONE SUPABASE (SCHEMA 'atletica') ---
@st.cache_resource
def init_supabase():
    opts = ClientOptions(schema="atletica")
    return create_client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_KEY"], options=opts)

supabase = init_supabase()

# --- FUNZIONI DATABASE ---
def get_allenamento_by_data(data_scelta):
    res = supabase.table("allenamenti").select("*").eq("data", str(data_scelta)).execute()
    return res.data[0] if res.data else None

def salva_allenamento(data_scelta, ore):
    dati = {"data": str(data_scelta), "ore": float(ore)}
    supabase.table("allenamenti").upsert(dati, on_conflict="data").execute()

def elimina_allenamento(data_scelta):
    supabase.table("allenamenti").delete().eq("data", str(data_scelta)).execute()

def get_allenamenti_anno(anno):
    res = supabase.table("allenamenti").select("*").gte("data", f"{anno}-01-01").lte("data", f"{anno}-12-31").execute()
    return res.data

def get_impostazioni():
    res = supabase.table("impostazioni").select("*").eq("id", 1).execute()
    return res.data[0] if res.data else {"tariffa_oraria": 15.0, "email_amministrazione": ""}

def update_impostazioni(tariffa, email_amm):
    supabase.table("impostazioni").update({"tariffa_oraria": float(tariffa), "email_amministrazione": email_amm}).eq("id", 1).execute()

def get_iban_list():
    res = supabase.table("conti_iban").select("*").order("id").execute()
    return res.data

def aggiungi_iban(etichetta, iban):
    supabase.table("conti_iban").insert({"etichetta": etichetta, "iban": iban}).execute()

def elimina_iban(id_iban):
    supabase.table("conti_iban").delete().eq("id", id_iban).execute()
# --- COMPILAZIONE EXCEL ---
def genera_excel(dati_anno):
    wb = openpyxl.load_workbook("template.xlsx")
    ws = wb.active

    # Pulisce le celle delle ore (righe 4-34, colonne ogni 5 da H=8)
    for m in range(1, 13):
        col = 8 + (m - 1) * 5
        for r in range(4, 35):
            ws.cell(row=r, column=col).value = None

    # Inserisce le ore salvate
    for row in dati_anno:
        dt = datetime.strptime(row["data"], "%Y-%m-%d")
        colonna_ore = 8 + (dt.month - 1) * 5
        riga_giorno = 3 + dt.day
        ws.cell(row=riga_giorno, column=colonna_ore).value = float(row["ore"])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# --- INVIO GMAIL ---
def invia_email_gmail(destinatario, oggetto, corpo, file_bytes, nome_file):
    msg = EmailMessage()
    msg["Subject"] = oggetto
    msg["From"] = st.secrets["GMAIL_MITTENTE"]
    msg["To"] = destinatario
    msg.set_content(corpo)
    msg.add_attachment(
        file_bytes.getvalue(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=nome_file,
    )
    with smtplib.SMTP_SSL("https://gmail.com", 465) as smtp:
        smtp.login(st.secrets["GMAIL_MITTENTE"], st.secrets["GMAIL_APP_PASSWORD"])
        smtp.send_message(msg)

# --- INTERFACCIA A 3 SCHERMATE ---
nomi_mesi = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno",
             "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"]

tab1, tab2, tab3 = st.tabs(["➕ Segna Ore", "📤 Fine Mese", "⚙️ Manutenzione"])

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
# SCHERMATA 2: COMPILAZIONE E SPEDIZIONE
# ==========================================
with tab2:
    st.subheader("Chiusura e Invio Mensile")
    oggi = date.today()
    # A inizio mese (primi 10 giorni), propone in automatico il mese appena passato
    mese_default = oggi.month - 1 if (oggi.day <= 10 and oggi.month > 1) else (12 if oggi.day <= 10 else oggi.month)
    anno_default = oggi.year - 1 if (oggi.day <= 10 and oggi.month == 1) else oggi.year

    mese_sel = st.selectbox("Mese di riferimento", range(1, 13), index=mese_default - 1, format_func=lambda x: nomi_mesi[x - 1])
    anno_sel = st.number_input("Anno", min_value=2024, max_value=2035, value=anno_default)

    dati_anno = get_allenamenti_anno(anno_sel)
    imp = get_impostazioni()
    lista_iban = get_iban_list()

    ore_mese = sum(float(r["ore"]) for r in dati_anno if datetime.strptime(r["data"], "%Y-%m-%d").month == mese_sel)
    compenso = ore_mese * float(imp["tariffa_oraria"])

    c1, c2 = st.columns(2)
    c1.metric("Ore Totali", f"{ore_mese:.1f} h")
    c2.metric("Compenso", f"€ {compenso:.2f}")

    st.divider()

    # Selezione IBAN per il bonifico
    iban_scelto_str = ""
    if lista_iban:
        opzioni_iban = {f"{item['etichetta']} ({item['iban']})": item['iban'] for item in lista_iban}
        scelta_label = st.selectbox("Conto IBAN per l'accredito", list(opzioni_iban.keys()))
        iban_scelto_str = opzioni_iban[scelta_label]
    else:
        st.warning("Nessun IBAN salvato. Aggiungine uno nella scheda Manutenzione.")

    destinatario = imp["email_amministrazione"]
    st.caption(f"Destinatario impostato: **{destinatario}**")

    oggetto_mail = f"Monte ore allenamenti - {nomi_mesi[mese_sel - 1]} {anno_sel}"
    nota_iban = f"\n\nSi prega di effettuare il bonifico sul seguente IBAN:\n{iban_scelto_str}" if iban_scelto_str else ""
    corpo_mail = (
        f"Buongiorno,\n\n"
        f"in allegato trasmetto il foglio monte ore aggiornato a {nomi_mesi[mese_sel - 1]} {anno_sel} "
        f"(Totale mese: {ore_mese:.1f} ore).{nota_iban}\n\n"
        f"Cordiali saluti."
    )

    with st.expander("Anteprima testo email"):
        corpo_editato = st.text_area("Modifica testo se necessario", value=corpo_mail, height=180)

    if st.button("🚀 COMPILA EXCEL E SPEDISCI ORA", type="primary", use_container_width=True):
        if not destinatario:
            st.error("Inserisci prima l'email dell'amministrazione in Manutenzione.")
        else:
            try:
                excel_file = genera_excel(dati_anno)
                nome_file = f"Monte_Ore_{anno_sel}_{nomi_mesi[mese_sel - 1]}.xlsx"
                invia_email_gmail(destinatario, oggetto_mail, corpo_editato, excel_file, nome_file)
                st.success(f"✅ File '{nome_file}' compilato e inviato a {destinatario}!")
            except Exception as e:
                st.error(f"Errore durante l'invio: {e}")

# ==========================================
# SCHERMATA 3: MANUTENZIONE E DATI
# ==========================================
with tab3:
    st.subheader("Parametri Generali")
    imp_attuali = get_impostazioni()
    nuova_tariffa = st.number_input("Tariffa Oraria (€)", min_value=1.0, max_value=200.0, value=float(imp_attuali["tariffa_oraria"]), step=0.5)
    nuova_email = st.text_input("Email Amministrazione Società", value=imp_attuali["email_amministrazione"])

    if st.button("💾 SALVA IMPOSTAZIONI", type="primary", use_container_width=True):
        update_impostazioni(nuova_tariffa, nuova_email.strip())
        st.success("Impostazioni salvate!")
        st.rerun()

    st.divider()
    st.subheader("Gestione Conti IBAN")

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
        st.write("**I tuoi IBAN salvati:**")
        for c in conti:
            with st.container(border=True):
                st.markdown(f"**{c['etichetta']}**\n\n`{c['iban']}`")
                if st.button("🗑️ Rimuovi", key=f"del_iban_{c['id']}", use_container_width=True):
                    elimina_iban(c["id"])
                    st.rerun()
st.divider()
if st.button("🔒 ESCI / BLOCCA APP", use_container_width=True):
    st.session_state.autenticato = False
    st.rerun()
