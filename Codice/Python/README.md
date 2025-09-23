# PROGRAMMA ESEGUIBILE DA TERMINALE PER IL CALCOLO DELLA TABELLA DI PARSING DI UNA GRAMMATICA

Questo progetto implementa un analizzatore sintattico **LL(k)** con funzioni per:
- Calcolo degli insiemi **FIRST_k** e **FOLLOW_k**.
- Costruzione della **tabella di parsing LL(k)** (colonne = lookahead di lunghezza <= k, includendo i casi con `$`).
- *(Opzionale)* **Parsing di una stringa** con tracciamento passo-passo (stack, input residuo, azioni).
- *(Opzionale)* **Backtracking (DFS)** su celle ambigue della tabella, con log del **percorso scelto**.
- *(Opzionale)* **Rimozione della ricorsione sinistra** e **fattorizzazione sinistra** di prefissi comuni (soglia >= k) con confronto prima/dopo.

Tutti i risultati vengono esportati in un **file Excel (.xlsx)** con più fogli.

---

## Requisiti

- Python **3.8+**
- Librerie Python:
  - `pandas`
  - `openpyxl` (scrittura Excel)

Installazione rapida:
```bash
pip install pandas openpyxl
```

---

## Struttura ed entrypoint

Sono previsti due entrypoint da riga di comando:

- `llk_parser_stringhe.py` -> **programma principale**
- `llk.py` -> **launcher** che richiama il principale con gli stessi argomenti

---

## Utilizzo

### Sintassi generale

```bash
python llk_parser_stringhe.py -g FILE --k K --out FILE.xlsx   [--input "TOKENS SEPARATI DA SPAZI"] [--start SIMBOLO] [-r] [-f]

# oppure

python llk.py -g FILE --k K --out FILE.xlsx   [--input "TOKENS SEPARATI DA SPAZI"] [--start SIMBOLO] [-r] [-f]
```

### Parametri

- `--grammatica, -g` **(obbligatorio)**  
  Percorso del file di testo contenente la grammatica.

- `--k` *(default: 1)*  
  Valore del lookahead per il parsing **LL(k)**.

- `--out, -o` **(obbligatorio)**  
  Percorso del file Excel di output da generare.

- `--input, -i` *(opzionale)*  
  Stringa da analizzare, **token separati da spazi** (non includere `$`).  
  Se omessa, il programma genera solo FIRST_k, FOLLOW_k e ParsingTable.

- `--start` *(opzionale)*  
  Simbolo iniziale della grammatica (se assente, viene dedotto dal file).

- `--ricorsione, -r` *(opzionale)*  
  Rileva ed elimina **ricorsione sinistra**. In Excel viene creato un foglio "**Ricorsione**" con confronto **prima/dopo** o un messaggio se non necessaria.

- `--fattorizzazione, -f` *(opzionale)*  
  Esegue **fattorizzazione sinistra** di prefissi comuni **di lunghezza >= k**. In Excel viene creato un foglio "**Fattorizzazione**" con confronto **prima/dopo** o un messaggio se non necessaria.

---

## Formato del file di grammatica

Intestazioni (una per riga):
- `%T:` elenco dei **terminali** (separati da spazi)  
- `%N:` elenco dei **non terminali** (separati da spazi)  
- `%S:` **simbolo iniziale**  
- `%P:` inizio della sezione **produzioni**

Produzioni (una per riga dopo `%P:`):
```
TESTA -> CORPO1 | CORPO2 | ...
```
dove il **corpo** contiene terminali e/o non terminali separati da spazi; usare uno dei seguenti simboli (`ε`,`eps`,`EPS`,`epsilon`,`EPSILON`) per la produzione vuota.

**Esempio**
```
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
```

---

## Output in Excel

A seconda dei flag/parametri, il file `.xlsx` può contenere questi fogli:

- **FIRST_k** - insiemi FIRST_k (per tutti i simboli)
- **FOLLOW_k** - insiemi FOLLOW_k (per tutti i non terminali)
- **ParsingTable** - tabella LL(k) (colonne = lookahead di lunghezza <= k, inclusi i casi con `$`)
- **Ricorsione** *(se `-r`)* confronto produzioni **prima/dopo** o messaggio "nessuna ricorsione"
- **Fattorizzazione** *(se `-f`)* - confronto produzioni **prima/dopo** o messaggio "nessuna fattorizzazione necessaria (soglia k=...)"
- **Riassunto** *(se `--input`)* - esito `ACCEPT/REJECT`, messaggi e **MaxBacktrackDepth**
- **Passaggi_Parsing** *(se `--input`)* - trace passo-passo: pila (stack), input residuo, azioni (match/espansioni/errori)
- **Percorso_Scelto** *(se `--input`)* - log delle **biforcazioni**: produzioni candidate per una cella, scelta adottata, esito (utile per debug)

> Se l'Excel di destinazione risulta **aperto/bloccato**, l'output viene salvato con un **nome alternativo** aggiungendo un timestamp.

---

## Metodo di parsing (LL(k) con lookahead <= k e DFS opzionale)

- **Lookahead**: fino a *k* simboli dell'input residuo; se l'input termina prima, si usano chiavi che includono `$` (es. `c$`, `$`).  
- **Passi deterministici**: se la cella `M[X, lookahead]` contiene **una sola** produzione, viene applicata direttamente; coi **terminali** si effettua il match consumando l'input.  
- **Ambiguità**: se la cella contiene **più** produzioni, il parser prova le alternative in **ordine** con **backtracking** (DFS) fino al limite massimo configurato (default 10).  
- **Accettazione**: successo quando **stack** e **input** sono entrambi ridotti a `$`.  
- **Tracciamento**: tutti i passi sono riportati nei fogli **Passaggi_Parsing** e **Percorso_Scelto**.

---

## Esempi d'uso

### Solo calcolo FIRST/FOLLOW/ParsingTable
```bash
python llk_parser_stringhe.py -g grammar.txt -k 2 -o risultato.xlsx
```

### Calcolo + parsing di una stringa (con trace e log decisioni)
```bash
python llk_parser_stringhe.py -g grammar.txt -k 2 -o risultato.xlsx   --input "a a b c" --start S -r -f
```

---

## Note

- Il simbolo **`$`** rappresenta la **fine dell'input** e **non va** inserito manualmente con `--input`.  
- I simboli **`ε`,`eps`,`EPS`,`epsilon`,`EPSILON`** indicano la produzione vuota.  
- La tabella **ParsingTable** può avere **più produzioni per cella**; in tal caso interviene il **backtracking (DFS)** con tracciamento del percorso.  

