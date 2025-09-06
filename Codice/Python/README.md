# PROGRAMMA ESEGUIBILE DA TERMINALE PER IL CALCOLO DELLA TABELLA DI PARSING DI UNA GRAMMATICA

Questo programma implementa un analizzatore sintattico LL(k) che permette di:

- Calcolare gli insiemi FIRST_k e FOLLOW_k di una grammatica.
- Generare la tabella di parsing LL(k).
- (Opzionale) Eseguire il parsing di una stringa di input e produrre un tracciamento passo-passo.
- (Opzionale) Rilevare ed eliminare la ricorsione sinistra dalla grammatica e mostrare il confronto prima/dopo.

Tutti i risultati vengono esportati in un file Excel (.xlsx) con più fogli.

---------------------------------------------------------------------

## REQUISITI

- Python 3.8+
- Librerie:
  - pandas
  - openpyxl (per l’output Excel)

Installa le dipendenze da terminale usando:

  pip install pandas openpyxl


---------------------------------------------------------------------

## UTILIZZO

Sono disponibili due entrypoint:

- `llk_parser_stringhe.py` -> programma principale.
- `llk.py` -> semplice launcher che richiama il primo con gli stessi argomenti.

### Sintassi comando

  python llk_parser_stringhe.py -g FILE --k K --out FILE.xlsx [--input STRINGA] [--start SIMBOLO] [-r]

  oppure

  python llk.py -g FILE --k K --out FILE.xlsx [--input STRINGA] [--start SIMBOLO] [-r]

---------------------------------------------------------------------

## DESCRIZIONE PARAMETRI

- `--grammatica, -g` (obbligatorio)  
  File di testo contenente la grammatica.

- `--k` (default: 1)  
  Valore di k per LL(k).

- `--out, -o` (obbligatorio)  
  Percorso del file Excel da generare.

- `--input, -i` (opzionale)  
  Stringa da analizzare, con token separati da spazi (senza `$`).  
  Se non fornita, il programma non esegue il parsing e genera solo i fogli di grammatica.

- `--start` (opzionale)  
  Simbolo iniziale della grammatica (se omesso, viene preso dal file della grammatica).

- `--ricorsione, -r` (opzionale)  
  Se presente, abilita la rilevazione ed eliminazione della ricorsione sinistra.  
  In questo caso, l’Excel includerà un foglio aggiuntivo “Grammatica” con il confronto Produzioni (prima/dopo).

---------------------------------------------------------------------

## FORMATO FILE DELLA GRAMMATICA

Il file della grammatica deve rispettare questa sintassi:

- Dichiarazioni iniziali (una per riga):
  - `%T:` elenco dei terminali, separati da spazi.
  - `%N:` elenco dei non-terminali, separati da spazi.
  - `%S:` simbolo iniziale della grammatica.
  - `%P:` indica l’inizio della sezione delle produzioni.

- Produzioni (una per riga, dopo `%P:`):  
  - Sintassi: `TESTA -> CORPO` 
  - Il corpo può contenere:
    - terminali e/o non-terminali separati da spazi,
    - il simbolo `ε` per la produzione vuota,
    - più alternative separate da `|`.

### Esempio di file valido

%T: a b c d
%N: S A B C D E
%S: S
%P:
S -> A B | C
A -> a A | ε
B -> b D | C E
C -> c | ε
D -> d | A
E -> c | ε

---------------------------------------------------------------------

## ESEMPI

### Senza stringa da analizzare

  python llk_parser_stringhe.py -g grammar_esempio.txt -k 2 -o risultato.xlsx

Output Excel con 5 fogli:
1. FIRST_k
2. FOLLOW_k
3. ParsingTable
4. Riassunto (esito dell’analisi)
5. Passaggi_Parsing (dettaglio step per step)  
(+ opzionale "Grammatica" se usi `-r`)

---------------------------------------------------------------------

## NOTE

- Se il file Excel di destinazione è già aperto, il programma salva l’output con un nome alternativo (ad esempio `risultato_<timestamp>.xlsx`).
- Il carattere `$` rappresenta la fine dell’input. Non va incluso manualmente nella stringa di input.
- Il simbolo `ε` viene usato per le produzioni vuote.