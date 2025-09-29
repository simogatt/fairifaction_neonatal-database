# Cell 1 – import
import pandas as pd
import hashlib


def genera_codice_id(cognome, nome, data_nascita, ):
    if pd.isna(cognome) or pd.isna(nome) or pd.isna(data_nascita):
        return None
    data_str = pd.to_datetime(data_nascita, format="%d/%m/%Y", errors="coerce")
    if pd.isna(data_str):
        return None
    return f"{cognome.strip().lower()}_{nome.strip().lower()}_{data_str.strftime('%Y%m%d')}"



# Cell 2 – carico VLBW
sheets_to_load = ["24-26", "21-23", "18-20", "15-17"]
all_sheets = pd.read_excel("DB VLBW 15-24.xlsx", sheet_name=sheets_to_load)
df_vlbw = pd.concat(all_sheets.values(), ignore_index=True)
#df_VLBW["codice_id"] = df_VLBW.apply(lambda r: genera_codice_id(r["Nome"], r["Cognome"]), axis=1)
print(" vlbw" , df_vlbw.columns)
print("Caricamento completato. Numero di pazienti VLBW:", len(df_vlbw))

# -------- Preprocessing VLBW --------
# Rinomina DN in Data nascita per uniformità
df_vlbw.rename(columns={"DN": "Data nascita"}, inplace=True)
df_vlbw.rename(columns={"PESO": "peso"}, inplace=True)
df_vlbw.rename(columns={"Cognome": "cognome", "Nome": "nome", "Data nascita": "data_nascita", "EG":"eg","IVH GRADO":"ivh" }, inplace=True)
df_vlbw.columns = df_vlbw.columns.str.strip().str.lower()

# Crea codice_id
df_vlbw["codice_id"] = df_vlbw.apply(lambda r: genera_codice_id(r["cognome"], r["nome"], r["data_nascita"], ), axis=1)
#-------------------------------------Pre processing griffith-------------------------------------
# Cell 3 – carico Griffith
df_griffith = pd.read_excel("VLBW griff dal 2012.xlsx")

print(df_griffith.columns)
print("Caricamento completato. Numero di pazienti Griffith:", len(df_griffith))
df_griffith.rename(columns={"P.N.": "peso"}, inplace=True)

df_griffith.rename(columns={"Cognome": "cognome", "Nome": "nome", "Data nascita": "data_nascita", "E.G.":"eg", "IVH":"ivh"}, inplace=True)

df_griffith.columns = df_griffith.columns.str.strip().str.lower()

df_griffith["codice_id"] = df_griffith.apply(lambda r: genera_codice_id(r["cognome"], r["nome"], r["data_nascita"], ), axis=1)

# DATABASE RM-sam
df_RM = pd.read_excel("Database RM-sam.xlsx")
print("Caricamento completato. Numero di pazienti RM-sam:", len(df_RM))

df_RM.rename(columns={"nato": "data_nascita", "nat peso":"peso"}, inplace=True)
df_RM["codice_id"] = df_vlbw.apply(lambda r: genera_codice_id(r["cognome"], r["nome"], r["data_nascita"], ), axis=1)
colonne_comuni = ["nome", "cognome", "data_nascita", "codice_id", "peso","eg", "cbh", "pvl", "nec", "ivh"]

df_griffith_sub = df_griffith[colonne_comuni].copy()
df_griffith_sub["origine"] = "Griffith"

df_vlbw_sub = df_vlbw[colonne_comuni].copy()
df_vlbw_sub["origine"] = "VLBW"

df_RM_sub = df_RM[colonne_comuni].copy()
df_RM_sub["origine"] = "RM-sam"

# Rimuove colonne duplicate da vlbw_sub
df_vlbw_sub = df_vlbw_sub.loc[:, ~df_vlbw_sub.columns.duplicated()]

# Ora puoi concatenare
df_all = pd.concat([df_griffith_sub, df_vlbw_sub, df_RM_sub], ignore_index=True)



#4. Concatena e identifica duplicati con peso diverso
print("colonne finali_gr sono:", df_griffith_sub.columns)
print("colonne finalisi_vlbw sono:", df_vlbw_sub.columns)
print("colonne finali_RM sono:", df_RM_sub.columns)


df_all = pd.concat([df_griffith_sub, df_vlbw_sub, df_RM_sub], ignore_index=True)

# Assicurati che 'data_nascita' sia in formato datetime
df_all['data_nascita'] = pd.to_datetime(df_all['data_nascita'], errors='coerce')

# Tieni solo i pazienti con lo stesso codice_id ma peso diverso
duplicati = df_all[df_all.duplicated("codice_id", keep=False)]

#

# Raggruppa e filtra dove ci sono due origini e i pesi sono diversi
gruppo_pesi_diversi = (
    duplicati.groupby("codice_id")
    .filter(lambda g: len(g["origine"].unique()) > 1 and g["peso"].nunique() > 1)
)

gruppo_pesi_diversi.to_excel("pazienti_peso_diverso.xlsx", index=False)

SOGLIA_DIFFERENZA = 50  # in grammi
def filtro_valido(g):
    origini_ok = len(g["origine"].unique()) > 1
    pesi_validi = g["peso"].notna().sum() >= 2
    if not (origini_ok and pesi_validi):
        return False

    pesi = g["peso"].dropna().unique()
    if len(pesi) < 2:
        return False

    # Confronta tutte le differenze tra pesi unici
    for i in range(len(pesi)):
        for j in range(i + 1, len(pesi)):
            if abs(pesi[i] - pesi[j]) > 50:
                return True
    return False



# Raggruppa e filtra dove ci sono due origini e la data di nascita è diversa
gruppo_data_diversa = (
    duplicati.groupby('codice_id')
    .filter(lambda g: len(g['origine'].unique()) > 1 and g['data_nascita'].nunique() > 1)
)

# Salva il risultato su Excel
gruppo_data_diversa.to_excel("pazienti_data_nascita_diversa.xlsx", index=False)


def converti_eg(eg_val):
    if pd.isna(eg_val):
        return None
    try:
        eg_val = float(eg_val)
    except:
        return None

    settimane = int(eg_val)
    decimali = round((eg_val - settimane) * 100)

    # Mappa precisa da centesimi a giorni
    mappa_giorni = {
        0: 0, 14: 1, 28: 2, 43: 3, 57: 4, 71: 5, 85: 6
    }

    giorni = mappa_giorni.get(decimali, None)

    # Se il valore non è in mappa (es. 15, 29...), fallisce
    if giorni is None:
        return None

    return f"{settimane}+{giorni}"




duplicati["eg_convertita"] = duplicati["eg"].apply(converti_eg)
gruppo_eg_diversi = (
    duplicati.groupby("codice_id")
    .filter(lambda g: len(g["origine"].unique()) > 1 and g["eg_convertita"].nunique() > 1)
)


gruppo_eg_diversi.to_excel("pazienti_eg_diverso_convertito.xlsx", index=False)

# Raggruppa e filtra dove ci sono due origini e i pesi sono diversi

#-------------------cbh-------------------
gruppo_cbh_diversi = (
    duplicati.groupby("codice_id")
    .filter(lambda g: len(g["origine"].unique()) > 1 and g["cbh"].nunique() > 1)
)

# Salva su Excel
gruppo_cbh_diversi.to_excel("pazienti_cbh_diverso.xlsx", index=False)

#------------- pvl---------------------------

gruppo_pvl_diversi = (
    duplicati.groupby("codice_id")
    .filter(lambda g: len(g["origine"].unique()) > 1 and g["pvl"].nunique() > 1)
)

# Salva su Excel
gruppo_pvl_diversi.to_excel("pazienti_pvl_diverso.xlsx", index=False)

#- ----------NEC---------------------------

gruppo_nec_diversi = (
    duplicati.groupby("codice_id")
    .filter(lambda g: len(g["origine"].unique()) > 1 and g["nec"].nunique() > 1)
)

# Salva su Excel
gruppo_nec_diversi.to_excel("pazienti_nec_diverso.xlsx", index=False)
#--------------------------- IVH---------------------------
# Gruppo per codice_id e calcolo massimo e minimo
diff_ivh = duplicati.groupby("codice_id")["ivh"].agg(["min", "max"])
print()
diff_ivh["differenza"] = diff_ivh["max"] - diff_ivh["min"]

# Seleziona solo quelli con differenza > 2
ivh_sospetti = diff_ivh[diff_ivh["differenza"] > 2].reset_index()

# Opzionale: unisci con i dati originali per vedere i dettagli
differenze_ivh = duplicati.merge(ivh_sospetti[["codice_id"]], on="codice_id")



gruppo_ivh_diversi = (
    differenze_ivh.groupby("codice_id")
    .filter(lambda g: len(g["origine"].unique()) > 1 and g["ivh"].nunique() > 1)
)

# Salva su Excel
gruppo_ivh_diversi.to_excel("pazienti_ivh_diverso.xlsx", index=False)