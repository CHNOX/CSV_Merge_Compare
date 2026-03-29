import os
import pandas as pd
from tkinter import Tk, filedialog
import tkinter as tk
from datetime import datetime

def select_folder():
    root = Tk()
    root.withdraw()  # Nasconde la finestra principale
    folder_path = filedialog.askdirectory()  # Apre il prompt di selezione cartella
    return folder_path

def csvs_to_excel(folder_path, output_excel_file):
    # Lista di tutti i file CSV nella cartella
    csv_files = [f for f in os.listdir(folder_path) if f.endswith('.csv')]

    # Crea un oggetto ExcelWriter per scrivere più fogli
    with pd.ExcelWriter(output_excel_file, engine='xlsxwriter') as writer:
        for csv_file in csv_files:
            # Leggi ogni file CSV
            file_path = os.path.join(folder_path, csv_file)
            df = pd.read_csv(file_path)

            # Usa il nome del file (senza estensione) come nome del foglio
            sheet_name = os.path.splitext(csv_file)[0]

            # Scrivi il DataFrame nel file Excel come foglio distinto
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"Tutti i file CSV sono stati salvati in {output_excel_file}")
    
    
# Funzione per selezionare il file Excel
def seleziona_file_excel():
    root = tk.Tk()
    root.withdraw()  # Nascondi la finestra principale di Tkinter
    file_path = filedialog.askopenfilename(
        title="Seleziona un file Excel",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    return file_path


# Funzione per selezionare la colonna chiave
def seleziona_colonna_chiave(df):
    # Elenca le colonne con i rispettivi numeri
    print("Seleziona il numero della colonna chiave per il confronto:")
    for i, col in enumerate(df.columns):
        print(f"{i}: {col}")

    # Chiedi all'utente di selezionare il numero della colonna
    while True:
        try:
            scelta = int(input("Inserisci il numero della colonna: "))
            if scelta >= 0 and scelta < len(df.columns):
                colonna_chiave = df.columns[scelta]
                print(f"Hai selezionato la colonna: {colonna_chiave}")
                return colonna_chiave
            else:
                print("Numero non valido. Riprova.")
        except ValueError:
            print("Input non valido. Inserisci un numero.")


# Funzione per confrontare due tabelle
def confronta_tabelle(file_excel, foglio1, foglio2):
    # Leggi le tabelle dai due fogli Excel
    df1 = pd.read_excel(file_excel, sheet_name=foglio1)
    df2 = pd.read_excel(file_excel, sheet_name=foglio2)

    # Seleziona la colonna chiave tramite il prompt
    colonna_chiave = seleziona_colonna_chiave(df1)

    # Creare una lista per memorizzare le differenze
    differenze = []

    # Itera attraverso i record della prima tabella
    for _, row1 in df1.iterrows():
        # Ottieni il valore della colonna chiave
        chiave = row1[colonna_chiave]

        # Trova il record corrispondente nella seconda tabella
        row2 = df2[df2[colonna_chiave] == chiave]

        # Se esiste un record corrispondente
        if not row2.empty:
            # Confronta i valori campo per campo
            for col in df1.columns:
                if col != colonna_chiave:  # Salta la colonna chiave
                    val1 = row1[col]
                    val2 = row2[col].values[0]

                    # Se entrambi i valori sono NaN, salta il confronto
                    if pd.isna(val1) and pd.isna(val2):
                        continue

                    # Se i valori non corrispondono, aggiungili alla lista delle differenze
                    if val1 != val2:
                        differenze.append({
                            'Colonna Chiave': chiave,
                            'Colonna': col,
                            foglio1: val1,
                            foglio2: val2
                        })
        else:
            # Se non c'è corrispondenza nella tabella 2, puoi segnalare l'assenza
            differenze.append({
                'Colonna Chiave': chiave,
                'Colonna': 'Nessun match nella tabella 2',
                foglio1: row1.to_dict(),
                foglio2: 'Nessun record'
            })

    # Converti le differenze in un DataFrame
    df_differenze = pd.DataFrame(differenze)

    # Salva le differenze in un nuovo foglio Excel
    with pd.ExcelWriter(file_excel, mode='a', engine='openpyxl') as writer:
        df_differenze.to_excel(writer, sheet_name='Differenze', index=False)

    return df_differenze



if __name__ == "__main__":
    # Seleziona la cartella contenente i file CSV
    folder = select_folder()

    if folder:
        # Ottieni il nome della cartella senza il percorso completo
        folder_name = os.path.basename(folder)

        # Ottieni la data corrente in formato YYYYMMDD
        current_date = datetime.now().strftime('%Y%m%d')

        # Specifica il nome del file Excel di output
        output_file = os.path.join(folder, f'Quadrature_{folder_name}_{current_date}.xlsx')

        # Converte i CSV in fogli di Excel
        csvs_to_excel(folder, output_file)
        
        # Esempio di utilizzo
        file_excel = seleziona_file_excel()  # Apre la finestra per la selezione del file
        foglio1 = 'MART'
        foglio2 = 'W12'
        
        if file_excel:  # Procedi solo se un file è stato selezionato
            differenze = confronta_tabelle(file_excel, foglio1, foglio2)
            print(differenze)
        else:
            print("Nessun file selezionato.")
    
    
    else:
        print("Nessuna cartella selezionata.")






