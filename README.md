# CSV Merge & Compare

Script Python per **unire più file CSV in un unico file Excel** (un foglio per file) e successivamente **confrontare due fogli dello stesso Excel** riga per riga su una colonna chiave, producendo un report delle differenze.

---

## Requisiti

- Python 3.x
- Librerie:
  ```
  pip install pandas xlsxwriter openpyxl
  ```
- `tkinter` (incluso di default in Python su Windows)

---

## Come funziona — Step by Step

### Step 1 — Selezione della cartella CSV

All'avvio, si apre una finestra di dialogo che chiede di **selezionare una cartella** contenente i file `.csv` da elaborare.

### Step 2 — Unione CSV → Excel

Il programma legge tutti i file `.csv` presenti nella cartella selezionata e li importa in un **unico file Excel**, dove:

- Ogni file CSV diventa un **foglio separato**
- Il nome del foglio corrisponde al **nome del file CSV** (senza estensione)
- Il file Excel di output viene salvato nella stessa cartella selezionata con il nome:

  ```
  Quadrature_{nome_cartella}_{YYYYMMDD}.xlsx
  ```

  Esempio: `Quadrature_DatiGennaio_20260329.xlsx`

### Step 3 — Selezione del file Excel da confrontare

Si apre una seconda finestra di dialogo per **selezionare il file Excel** su cui effettuare il confronto (tipicamente il file appena creato, ma può essere qualsiasi `.xlsx`/`.xls`).

### Step 4 — Selezione della colonna chiave

Il programma elenca tutte le colonne del primo foglio con il relativo numero indice e chiede di **inserire il numero** corrispondente alla colonna da usare come chiave di confronto (es. un ID, un codice articolo, ecc.).

```
Seleziona il numero della colonna chiave per il confronto:
0: ID
1: CodiceArticolo
2: Descrizione
...
Inserisci il numero della colonna: 1
```

### Step 5 — Confronto tra i due fogli

Il programma confronta i fogli **`MART`** e **`W12`** dell'Excel selezionato.

> **Nota:** i nomi dei fogli da confrontare (`MART` e `W12`) sono attualmente definiti nel codice. Per cambiare i fogli da confrontare, modificare le variabili `foglio1` e `foglio2` in fondo allo script.

Per ogni riga del foglio `MART`, il programma:

1. Cerca la riga corrispondente in `W12` tramite la colonna chiave
2. Se trova la corrispondenza, confronta **campo per campo** tutti gli altri valori
3. Registra ogni differenza trovata (valori NaN su entrambi i lati vengono ignorati)
4. Se non trova corrispondenza in `W12`, segnala il record come **senza match**

### Step 6 — Salvataggio delle differenze

Le differenze rilevate vengono salvate in un **nuovo foglio chiamato `Differenze`** all'interno dello stesso file Excel selezionato.

Il foglio `Differenze` contiene le colonne:

| Colonna Chiave | Colonna | MART | W12 |
|---|---|---|---|
| valore chiave | nome colonna con differenza | valore in MART | valore in W12 |

---

## Utilizzo

1. Esegui lo script:
   ```
   python csv_merge_compare.py
   ```
2. **Seleziona la cartella** contenente i file CSV
3. Attendi la creazione del file Excel di unione
4. **Seleziona il file Excel** da confrontare
5. **Inserisci il numero** della colonna chiave nel terminale
6. Trovi il foglio **`Differenze`** nel file Excel con il report completo

---

## Struttura del codice

| Funzione | Descrizione |
|---|---|
| `select_folder()` | Apre il dialog per selezionare la cartella CSV |
| `csvs_to_excel(folder, output)` | Legge i CSV e li scrive come fogli Excel |
| `seleziona_file_excel()` | Apre il dialog per selezionare il file Excel |
| `seleziona_colonna_chiave(df)` | Mostra le colonne e chiede la chiave via terminale |
| `confronta_tabelle(file, foglio1, foglio2)` | Esegue il confronto e salva le differenze |
