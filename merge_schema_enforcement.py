import pandas as pd
import glob
import os

# ====================================================================
# --- CONFIGURAZIONE UTENTE (NON DEVI CAMBIARE NIENTE QUI) ---
# ====================================================================

# 1. Definisci la cartella dove si trovano i file di input
INPUT_DIR = "..\\02-TEST\\406\\406"
# 2. Definisci il nome del file di output
OUTPUT_FILE = "output_finale_SCHEMA_TESTO_ottimizzato.xlsx"

# 3. !!! SCHEMA FISSO DI OUTPUT !!!
# ELENCO COMPLETO E ORDINE ESATTO di TUTTE le colonne richieste, fornito da te.
SCHEMA_OUTPUT = [
    'ESITO', 'CMCID', 'DESCRIPTION', 'Transaction type', 'Transaction date',
    'DE2 Account number', 'DE4 Transaction amount', 'DE5 Settlement amount',
    'DE6 Cardholder billing amount', 'DE26 Card Acceptor Business Code (MCC)',
    'DE49 Transaction currency code', 'DE50 Reconciliation currency code',
    'DE51 Cardholder billing currency code', 'DE43 S6 Country code',
    'DE9 Settlement conversion rate', 'DE10 Cardholder billing conversion rate',
    'DE14 Date Expiration', 'DE 22—POS Entry Mode', 'DE25 Message Reason Code',
    'DE32 Acquiring Institution ID Code', 'DE33 Forwarding Institution ID Code',
    'DE38 Approval code', 'DE42 Card Acceptor ID Code', 'DE43 Card acceptor name and location',
    'DE63 Transaction life cycle ID', 'DE93 Transaction destination institution ID code',
    'DE94 Transaction originator institution ID code', 'DE100 receiving institution identification code',
    'DE48 Additional data PDS0043', 'DE48 Additional data PDS0045',
    'DE48 Additional data PDS0670 S1 (Payer Name pos 1-25)',
    'DE48 Additional data PDS0670 S2 (Payer Address pos 26-55)',
    'DE48 Additional data PDS0670 S3 (Payer City pos 56-80)',
    'DE48 Additional data PDS0670 S4 (Payer State pos 81-83)',
    'DE48 Additional data PDS0670 S5 (Payer Country Code pos 84-86)',
    'DE48 Additional data PDS0670 S6 (Payer Postal Code pos 87-96)',
    'DE48 Additional data PDS0670 S7 (Payer Date of Birth pos 97-104)',
    'DE71 message number', 'DE48 Additional data PDS0501', 'DE48 Additional data PDS0505',
    'DE48 Additional data PDS0506', 'DE48 Additional data PDS0507', 'DE48 Additional data PDS0511',
    'DE48 Additional data PDS0596 S1', 'DE48 Additional data PDS0596 S2',
    'DE48 Additional data PDS0715 S1', 'DE48 Additional data PDS0715 S2',
    'DE48 Additional data PDS0715 S3', 'DE48 Additional data PDS0715 S4',
    'DE48 Additional data PDS0715 S5', 'DE48 Additional data PDS0715 S6',
    'DE48 Additional data PDS0715 S7', 'DE48 Additional data PDS0715 S8',
    'DE48 Additional data PDS0715 S9', 'DE48 Additional data PDS0715 S10',
    'DE48 Additional data PDS0715 S11', 'DE48 Additional data PDS0715 S12',
    'DE48 Account Number PDS0001', 'DE48 Reversal PDS0025', 'DE48 Cash Advances PDS0706',
    'DE48 Token Assurance Level PDS0058', 'DE48 Token Requestor ID PDS0059',
    'DE48 Wallet Identifier PDS0207', 'DE48 Device Type PDS0198',
    'DE48 Terminal Type PDS0023', 'DE48 ECB foreign exchange PDS0142',
    'DE48 Categori Code/Sub category PDS0218', 'DE54 Amounts, Additional',
    'DE48 Clearing Currency Conversion Identifier PDS0015'
]

# ====================================================================
# --- LOGICA DI ESECUZIONE ---
# ====================================================================

# Percorso completo per trovare tutti i file .xlsx nella directory di input
search_path = os.path.join(INPUT_DIR, "*.xlsx")
all_files = glob.glob(search_path)

if not all_files:
    print(f"ERRORE: Nessun file .xlsx trovato nella directory: {INPUT_DIR}")
else:
    print(f"Trovati {len(all_files)} file da elaborare...")

    # Lista per contenere tutti i DataFrames processati
    list_of_dfs = []

    # Iterazione su ogni file trovato
    for filename in all_files:
        print(f"   -> Elaborazione di: {os.path.basename(filename)}")

        try:
            # Legge il file Excel
            df_input = pd.read_excel(filename)

            # 1. Seleziona le colonne presenti e usa .reindex() per forzare lo schema
            available_cols = [col for col in SCHEMA_OUTPUT if col in df_input.columns]
            df_processed = df_input[available_cols].reindex(columns=SCHEMA_OUTPUT)

            # --- MODIFICA CRITICA PER IL FORMATO TESTO E IL WARNING ---
            # 2. CONVERTI TUTTO a tipo 'object' (stringa generica) PRIMA di riempire.
            # Questo evita il warning di Pandas.
            df_processed = df_processed.astype(object)

            # 3. Sostituisce tutti i valori mancanti (NaN) con stringhe vuote.
            df_processed = df_processed.fillna('')

            # 4. Se necessario, per massima sicurezza, si può forzare un secondo astype(str)
            # df_processed = df_processed.astype(str)
            # (Il passo 3, dopo l'astype(object), è solitamente sufficiente)
            # -----------------------------------------------------

            # Aggiunge il DataFrame processato alla lista principale
            list_of_dfs.append(df_processed)

        except Exception as e:
            print(f"ATTENZIONE: Errore durante l'elaborazione di {os.path.basename(filename)}: {e}")

    # Concatenazione di tutti i DataFrames in un unico DataFrame finale
    if list_of_dfs:
        final_df = pd.concat(list_of_dfs, ignore_index=True)

        # Salvataggio del risultato finale in un nuovo file Excel
        final_df.to_excel(OUTPUT_FILE, index=False)

        print("\n" + "=" * 50)
        print("✅ OPERAZIONE COMPLETATA CON SUCCESSO!")
        print(f"Dati uniti salvati in: {OUTPUT_FILE}")
        print(f"Schema mantenuto: {len(SCHEMA_OUTPUT)} colonne nell'ordine corretto, tutte come testo.")
        print(f"Numero totale di righe nel file di output: {len(final_df)}")
        print("=" * 50)
    else:
        print("\nERRORE: Nessun dato valido è stato elaborato. Controlla i file di input e lo SCHEMA_OUTPUT.")