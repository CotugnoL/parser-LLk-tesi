import argparse
import pandas as pd
import llk as base
import os, time
import copy

MAX_BACKTRACK_DEPTH = 10

# python llk_parser_stringhe.py --grammatica grammar_esempio.txt --k 2 --out risultato.xlsx  --input "a a b c" --start S -r -f

def dividi_oggetti(cella):
    """
    Normalizza il contenuto di una cella (da DataFrame o simile) restituendo una lista di simboli.

    Algoritmo
    ---------
    - Se la cella è None oppure NaN, restituisce [].
    - Se è già una lista/tupla/set, converte in lista.
    - Altrimenti converte in stringa e divide sugli apici di virgola (",").
    - Pulisce ogni elemento rimuovendo spazi iniziali/finali.
    - Converte le sequenze di escape comuni:
        * "\\$" diventa "$"
        * "\\ε" diventa "ε"
    - Restituisce la lista dei simboli normalizzati.

    Parametri
    ---------
    cella : object
        Contenuto di una cella, che può essere None, NaN, lista/tupla/set,
        o stringa con simboli separati da virgole.

    Ritorna
    -------
    list[str]
        Lista di simboli normalizzati.

    Esempi
    -------
    >>> dividi_oggetti("a, b, c")
    ['a', 'b', 'c']

    >>> dividi_oggetti({"a", "b"})
    ['a', 'b']

    >>> dividi_oggetti(r"\$, x, y")
    ['$', 'x', 'y']

    >>> dividi_oggetti(None)
    []
    """
    if cella is None or (isinstance(cella, float) and pd.isna(cella)):
        return []
    if isinstance(cella, (list, tuple, set)):
        oggetti = list(cella)
    else:
        oggetti = [x.strip() for x in str(cella).split(",")]
    norm = []
    for x in oggetti:
        if x == r"\$":
            x = "$"
        elif x == r"\ε":   
            x = "ε"
        norm.append(x)
    return norm

def join_in_sringhe(oggetti, mostra_eps=True):
    """
    Converte una lista di simboli/stringhe in una rappresentazione testuale unificata.

    Algoritmo
    ---------
    - Scorre gli elementi di `oggetti`:
        * Se l'elemento è "" (epsilon) e `mostra_eps=True`, lo rappresenta con "ε".
        * Se l'elemento è "" ma `mostra_eps=False`, lo ignora.
        * Se l'elemento è diverso da "", lo aggiunge normalmente.
    - Restituisce una stringa con gli elementi separati da virgole e spazi.

    Parametri
    ---------
    oggetti : list[str]
        Lista di simboli o stringhe da concatenare.
    mostra_eps : bool, opzionale (default=True)
        Se True, le stringhe vuote ("") vengono mostrate come "ε".
        Se False, le stringhe vuote vengono scartate.

    Ritorna
    -------
    str
        Stringa formattata con gli elementi concatenati, separati da ", ".

    Esempi
    -------
    >>> join_in_sringhe(["a", "b", ""])
    'a, b, ε'
    >>> join_in_sringhe(["a", "", "c"], mostra_eps=False)
    'a, c'
    """
    out = []
    for x in oggetti:
        if x == "" and mostra_eps:
            out.append("ε")
        elif x != "":
            out.append(x)
        else:
            pass
    return ", ".join(out)

def salvatggio_excell(percorso_out, write_):
    """
    Salva i risultati in un file Excel, gestendo conflitti con file già aperti.

    Algoritmo
    ---------
    - Se il file `percorso_out` esiste già:
        * Prova a rimuoverlo.
        * Se non è possibile (file aperto/bloccato), ignora l'errore.
    - Prova a scrivere l’output nel percorso richiesto usando un contesto
      `pd.ExcelWriter`.
    - Se l’operazione fallisce per `PermissionError` (tipico quando il file è
      aperto in Excel o in uso da altri processi):
        * Genera un nome alternativo aggiungendo un timestamp al nome base.
        * Scrive i risultati su questo nuovo file.
        * Avvisa l’utente del cambio di destinazione.

    Parametri
    ---------
    percorso_out : str
        Percorso del file Excel di output richiesto (es. "risultato.xlsx").
    write_ : Callable
        Funzione che riceve un `pd.ExcelWriter` aperto e scrive i vari fogli
        Excel (FIRST, FOLLOW, ParsingTable, ecc.).

    Ritorna
    -------
    str
        Percorso effettivo del file Excel scritto (può differire da quello
        richiesto se il file originale era bloccato).

    Effetti collaterali
    -------------------
    - Stampa un messaggio su console che conferma l’esportazione o segnala
      l’uso di un nome alternativo.
    """
    if os.path.exists(percorso_out):
        try:
            os.remove(percorso_out)
        except PermissionError:
            pass

    try:
        with pd.ExcelWriter(percorso_out) as writer:
            write_(writer)
        print(f"✅ Esportato: {percorso_out}")
        return percorso_out
    except PermissionError:
        base_name, ext = os.path.splitext(percorso_out)
        percorso_alt = f"{base_name}_{int(time.time())}{ext}"
        with pd.ExcelWriter(percorso_alt) as writer:
            write_(writer)
        print(f"⚠️ Il file '{percorso_out}' è aperto o bloccato. Ho scritto su: {percorso_alt}")
        return percorso_alt


def normalizzazione_cp(corpo_produzione):
    """
    Normalizza una produzione in una lista di simboli.

    Algoritmo
    ---------
    - Se `corpo_produzione` è una lista:
        * Se vuota, la considera come stringa vuota.
        * Se non vuota, prende il primo elemento.
    - Se è None, restituisce [] (produzione vuota).
    - Converte in stringa e rimuove spazi ai margini.
    - Se contiene una freccia ("→" o "->"), estrae solo la parte a destra.
    - Se il corpo è "" o "ε", restituisce [] (epsilon).
    - Altrimenti, divide la stringa in simboli separati da spazi e li restituisce come lista.

    Parametri
    ---------
    corpo_produzione : str | list | None
        Produzione da normalizzare, nelle varie forme che possono comparire
        in tabella (es. "A -> a B", ["A -> a B"], "", None, ecc.).

    Ritorna
    -------
    list[str]
        Lista di simboli del corpo della produzione.
        Lista vuota [] se la produzione rappresenta ε.

    Esempi
    -------
    >>> normalizzazione_cp("A -> a B")
    ['a', 'B']
    >>> normalizzazione_cp("A → ε")
    []
    >>> normalizzazione_cp(None)
    []
    >>> normalizzazione_cp(["A -> b"])
    ['b']
    """
    if isinstance(corpo_produzione, list):
        corpo_produzione = corpo_produzione[0] if corpo_produzione else ""
    if corpo_produzione is None:
        return []
    corpo_produzione = str(corpo_produzione).strip()
    if "→" in corpo_produzione:
        corpo_produzione = corpo_produzione.split("→", 1)[1].strip()
    elif "->" in corpo_produzione:
        corpo_produzione = corpo_produzione.split("->", 1)[1].strip()
    if corpo_produzione in ("", "ε"):
        return []
    return [s for s in corpo_produzione.split() if s]

def prossimo_look(stream, pos, k):
    """
    Calcola il lookahead di lunghezza k a partire da una certa posizione dell'input.

    Algoritmo
    ---------
    - Parte dalla posizione `pos` nella lista `stream`.
    - Concatenando simboli uno alla volta fino a lunghezza massima k:
        * Se si raggiunge il termine dello stream, si usa "$".
        * Se viene letto "$", si interrompe la costruzione (non aggiunge altri simboli).
    - Restituisce la stringa lookahead così ottenuta.

    Parametri
    ---------
    stream : list[str]
        Lista dei token dell'input, incluso il simbolo "$" come fine.
    pos : int
        Posizione corrente nell'input (indice nella lista).
    k : int
        Numero massimo di simboli da guardare in avanti.

    Ritorna
    -------
    str
        Stringa contenente da 1 a k simboli (interrotta se incontra "$").

    Esempi
    -------
    >>> prossimo_look(["a", "b", "c", "$"], 0, 2)
    'ab'
    >>> prossimo_look(["a", "b", "$"], 1, 3)
    'b$'
    >>> prossimo_look(["a", "$"], 0, 5)
    'a$'
    """
    s = ""
    for i in range(k):
        t = stream[pos + i] if pos + i < len(stream) else "$"
        s += t
        if t == "$":
            break
    return s
        
def run_llk_parse_dfs(
    parsing_table: dict,
    nonterminali: set,
    start_symbol: str,
    k: int,
    stringa_input: str,
    max_depth: int = MAX_BACKTRACK_DEPTH
):
    """
    Esegue il parsing LL(k) con **backtracking in profondità (DFS)** su tabella di parsing
    potenzialmente non deterministica (celle con più produzioni). Quando incontra una
    cella ambigua, prova le produzioni nell'ordine (DFS) finché trova un ramo che accetta
    oppure esaurisce le alternative / supera il limite di profondità.

    Algoritmo
    ---------
    Simula lo stack-based LL(k) con backtracking:

    - Stack iniziale: ["$", start_symbol]
    - Input: token della stringa separati da spazi seguiti da "$"
    - Passi deterministici:
        * Finché le celle sono **deterministiche** (0/1 produzione):
            - Se X è terminale:
                · se X == a: "match", pop di X e avanzamento dell'input
                · altrimenti: errore (chiusura del ramo)
            - Se X è non terminale:
                · M[X, la] = []  → errore (chiusura del ramo)
                · M[X, la] = [p] → applica produzione p e continua
    - Biforcazioni:
        * Se M[X, la] ha **n > 1** produzioni, si apre una biforcazione:
            · per i = 0..n-1 (ordine di tabella), crea un ramo e prova ricorsivamente
                applicando la i-esima produzione (DFS).
            · se un ramo termina in ACCEPT, l’algoritmo si ferma con successo.
            · se nessun ramo accetta, la biforcazione fallisce e si risale.
        * È imposto un limite di profondità (numero massimo di biforcazioni annidate):
            · se `depth >= max_depth` il ramo fallisce con messaggio dedicato.
    - Accetta quando sia lo stack sia l’input sono a "$".

    Tracciamento e log
    ------------------
    - `trace` (Passaggi_Parsing): lista di passi con
            { "Passo", "Stack", "Input", "Azione" }
        Include:
            · Situazione iniziale (Passo=0),
            · tutte le espansioni / match deterministici,
            · le righe di errore ai punti di chiusura del ramo,
            · la riga finale "ACCEPT" se il ramo va a buon fine.

    Assunzioni
    ----------
    - `parsing_table` ha il formato: M[A][lookahead] -> produzione | [produzioni]
        (può contenere liste con più produzioni).
    - `prossimo_look(stream, pos, k)` calcola il lookahead concatenando fino a k token
        (incluso "$").
    - `normalizzazione_cp(p)` restituisce la parte destra della produzione come lista
        di simboli (""/ε → lista vuota).

    Parametri
    ---------
    parsing_table : dict
        Tabella LL(k) (anche non deterministica): M[NonTerminale][lookahead] -> prod o [prod].
    nonterminali : set[str]
        Insieme dei non terminali della grammatica.
    start_symbol : str
        Simbolo iniziale.
    k : int
        Lookahead (lunghezza massima della chiave).
    stringa_input : str
        Input da analizzare: token separati da spazi (senza "$").
    max_depth : int
        Profondità massima di backtracking (numero di biforcazioni annidate).

    Ritorna
    -------
    (bool, str, list[dict], list[dict])
    
    - esito    : True se ACCEPT, False altrimenti
    - messaggio: "ACCEPT" oppure descrizione sintetica del fallimento "migliore"
    - trace    : passi del ramo accettante (o del fallimento più informativo)

    Errori gestiti
    --------------
    - Stack termina prima dell'input: "Errore: stack finito ma input non consumato".
    - Mismatch su terminale: "Errore: atteso 'X', trovato 'a'".
    - Cella vuota: "Errore: cella vuota per (X, la)".
    - Limite profondità: "Limite profondità backtracking (N) raggiunto in (X, la)".

    Note
    ----
    - L’ordine delle produzioni in M[X, la] determina l’ordine dei rami DFS.
    - La profondità si riferisce **solo** alle biforcazioni (non ai passi deterministici).
    - In caso di REJECT, viene restituito il trace del fallimento “più lungo” per facilitare il debug.
"""

    stream = [t for t in stringa_input.strip().split() if t] + ["$"]
    decision_log = []
    
    def log_action(stato, msg: str):
        """Appende una riga al trace con lo stack e l'input correnti."""
        stato["passo"] += 1
        stato["trace"].append({
            "Passo": stato["passo"],
            "Stack": stack_str(stato["stack"]),
            "Input": input_rest(stato["pos"]),
            "Azione": msg
        })

    def stack_str(stk): return " ".join(reversed(stk))
    def input_rest(pos): return " ".join(stream[pos:])

    best_fail = {"trace": [], "msg": "REJECT"}  #miglior fallimento, cioè quello che è arrivato più in profondità

    def applica_produzione(stato, X, la, produzione_testuale):
        """Applica una produzione testuale 'A -> α' allo stato (ritorna una copia aggiornata)."""
        nuovo = {
            "stack": list(stato["stack"]),
            "pos": stato["pos"],
            "passo": stato["passo"],
            "trace": list(stato["trace"]),
        }
        corpo = normalizzazione_cp(produzione_testuale)
        nuovo["stack"].pop()
        for sym in reversed(corpo):
            nuovo["stack"].append(sym)
        nuovo["passo"] += 1
        action = f"{X} → {' '.join(corpo) if corpo else 'ε'} [key={la}]"
        nuovo["trace"].append({
            "Passo": nuovo["passo"],
            "Stack": stack_str(nuovo["stack"]),
            "Input": input_rest(nuovo["pos"]),
            "Azione": action
        })
        return nuovo

    def registra_fallimento(stato, msg):
        nonlocal best_fail
        stato_local = {
            "trace": list(stato["trace"]),
            "msg": msg
        }
        if len(stato_local["trace"]) >= len(best_fail["trace"]):
            best_fail = stato_local

    def prova(stato, depth):
        """
        DFS: esegue passi deterministici finché non incontra una cella ambigua.
        Se ambigua: prova le produzioni nell'ordine, aumentando 'depth'.
        """
        while True:
            if not stato["stack"]:
                if stato["pos"] < len(stream):
                    log_action(stato, "Errore: stack finito ma input non consumato")
                    registra_fallimento(stato, "Errore: stack finito ma input non consumato")
                return False, None


            X = stato["stack"][-1]
            a = stream[stato["pos"]]
            la = prossimo_look(stream, stato["pos"], k)

            if X == "$":
                if a == "$":
                    if not decision_log:
                        decision_log.append({
                            "Decisione #": 0,
                            "NonTerminale": "-",
                            "Lookahead": "-",
                            "IndiceScelta": "-",
                            "ProduzioneScelta": "-",
                            "ProduzioniDisponibili": "-",
                            "Esito": "SUCCESS (nessuna biforcazione)"
                        })
                    log_action(stato, "ACCEPT")
                    return True, stato
                else:
                    log_action(stato, "Errore: stack finito ma input non consumato")
                    registra_fallimento(stato, "Errore: stack finito ma input non consumato")
                    return False, None

            if X not in nonterminali:
                if X == a:
                    stato["stack"].pop()
                    stato["pos"] += 1
                    stato["passo"] += 1
                    stato["trace"].append({
                        "Passo": stato["passo"],
                        "Stack": stack_str(stato["stack"]),
                        "Input": input_rest(stato["pos"]),
                        "Azione": f"Match {a}"
                    })
                    continue
                else:
                    log_action(stato, f"Errore: atteso '{X}', trovato '{a}'")
                    registra_fallimento(stato, f"Errore: atteso '{X}', trovato '{a}'")
                    return False, None

            riga = parsing_table.get(X, {})
            opzioni = riga.get(la, [])
            if not opzioni:
                log_action(stato, f"Errore: cella vuota per ({X}, {la})")
                registra_fallimento(stato, f"Errore: cella vuota per ({X}, {la})")
                return False, None

            if not isinstance(opzioni, (list, tuple)):
                opzioni = [opzioni]

            if len(opzioni) == 1:
                stato = applica_produzione(stato, X, la, opzioni[0])
                continue

            if depth >= max_depth:
                log_action(stato, f"Limite profondità backtracking ({max_depth}) raggiunto in ({X}, {la})")
                registra_fallimento(stato, f"Limite profondità backtracking ({max_depth}) raggiunto in ({X}, {la})")
                return False, None

            for idx, prod in enumerate(opzioni):
                decision_log.append({
                    "Decisione #": len(decision_log) + 1,
                    "NonTerminale": X,
                    "Lookahead": la,
                    "IndiceScelta": idx,
                    "ProduzioneScelta": str(prod),
                    "ProduzioniDisponibili": " | ".join(str(x) for x in opzioni),
                    "Esito": "TRY"
                })

                ramo = {
                    "stack": list(stato["stack"]),
                    "pos": stato["pos"],
                    "passo": stato["passo"],
                    "trace": list(stato["trace"])
                }
                ramo = applica_produzione(ramo, X, la, prod)

                ok, stato_finale = prova(ramo, depth + 1)
                if ok:
                    decision_log[-1]["Esito"] = "SUCCESS"
                    return True, stato_finale
                else:
                    decision_log[-1]["Esito"] = "FAIL (backtracking)"

            return False, None

    stato0 = {
        "stack": ["$", start_symbol],
        "pos": 0,
        "passo": 0,
        "trace": []
    }
    stato0["trace"].append({
        "Passo": 0,
        "Stack": " ".join(reversed(stato0["stack"])),   # S $
        "Input": " ".join(stream),                      # stringa + $
        "Azione": "Situazione iniziale"
    })

    ok, stato_ok = prova(stato0, depth=0)
    if ok:
        return True, "ACCEPT", stato_ok["trace"], decision_log
    else:
        return False, best_fail["msg"], best_fail["trace"], decision_log


def grammatica_diff_df(G_prima: dict, G_dopo: dict) -> pd.DataFrame:
    """
    Confronta due versioni di una grammatica (prima e dopo la trasformazione)
    e costruisce una tabella comparativa delle produzioni.

    Algoritmo:
      - Estrae le produzioni da entrambe le grammatiche (dizionari 'P').
      - Per ogni non terminale presente in almeno una delle due versioni:
        * Recupera la lista di produzioni prima e dopo.
        * Allinea le liste (aggiungendo stringhe vuote se una versione ha
          meno produzioni).
        * Registra le coppie "produzione prima" vs "produzione dopo".
      - Usa 'ε' per rappresentare la produzione vuota.

    Parametri
    ----------
    G_prima : dict
        Grammatica originale, con struttura { 'P': dict[str, list[list[str]]] }.
    G_dopo : dict
        Grammatica trasformata, stesso formato.

    Ritorna
    -------
    pd.DataFrame
        DataFrame con colonne:
          * "Testa"              : non terminale
          * "Produzione (prima)" : produzione originale
          * "Produzione (dopo)"  : produzione trasformata

    Uso tipico
    ----------
    - Mostrare differenze prima/dopo eliminazione della ricorsione sinistra.
    - Esportare la tabella in Excel per un confronto visivo.
    """
    righe = []
    P_prima = G_prima['P']
    P_dopo  = G_dopo['P']

    teste_all = sorted(set(P_prima.keys()) | set(P_dopo.keys()))
    for A in teste_all:
        prods_prima = [' '.join(p) if p else 'ε' for p in P_prima.get(A, [])]
        prods_dopo  = [' '.join(p) if p else 'ε' for p in P_dopo.get(A, [])]

        lungh = max(len(prods_prima), len(prods_dopo))
        for i in range(lungh):
            righe.append({
                "Testa": A,
                "Produzione (prima)": prods_prima[i] if i < len(prods_prima) else "",
                "Produzione (dopo)":  prods_dopo[i]  if i < len(prods_dopo)  else ""
            })
    return pd.DataFrame(righe)

def main():
    """
    Punto di ingresso principale del programma da riga di comando.

    Funzionalità:
      - Legge una grammatica da file testuale.
      - Esegue controlli preliminari di coerenza sulla grammatica.
      - (Opzionale) Se specificato il flag -r/--ricorsione, rileva ed elimina
        la ricorsione sinistra. Nel file Excel viene creato sempre un foglio
        dedicato ('Ricorsione'): se la ricorsione è stata eliminata contiene
        la grammatica prima e dopo, altrimenti un messaggio che indica che non
        era presente.
      - (Opzionale) Se specificato il flag -f/--fattorizzazione, rileva ed elimina
        i prefissi comuni (fattorizzazione sinistra) di lunghezza >= k.
        Nel file Excel viene creato sempre un foglio dedicato ('Fattorizzazione'):
        se la fattorizzazione è stata applicata contiene la grammatica prima e dopo,
        altrimenti un messaggio che indica che non era necessaria.
      - Calcola gli insiemi FIRST_k e FOLLOW_k.
      - Costruisce la tabella di parsing LL(k).
      - (Opzionale) Se fornita una stringa di input, esegue il parsing step-by-step
        e genera un tracciato dettagliato dell’analisi.

    Output:
      - Tutti i risultati vengono esportati in un file Excel (.xlsx) con fogli distinti:
        * 'Ricorsione'      risultato della trasformazione o messaggio se assente
        * 'Fattorizzazione' risultato della trasformazione o messaggio se non necessaria
        * 'FIRST_k'         insiemi FIRST_k
        * 'FOLLOW_k'        insiemi FOLLOW_k
        * 'ParsingTable'    tabella di parsing
        * 'Riassunto'       esito del parsing (solo se viene fornita una stringa)
        * 'Passaggi_Parsing' dettagli passo passo del parsing (solo se stringa fornita)

    Parametri da CLI
    ----------------
    --grammatica, -g : str
        Percorso del file di grammatica.
    --k : int (default=1)
        Valore k per LL(k).
    --out, -o : str
        File Excel di output.
    --input, -i : str (opzionale)
        Stringa di input da analizzare (token separati da spazi).
    --start : str (opzionale)
        Simbolo iniziale (default: quello del file grammatica).
    --ricorsione, -r : flag (opzionale)
        Se presente, abilita rilevamento ed eliminazione della ricorsione sinistra.
    --fattorizzazione, -f : flag (opzionale)
        Se presente, abilita rilevamento ed eliminazione dei prefissi comuni
        (fattorizzazione sinistra).
    """

    ap = argparse.ArgumentParser(description="Export LL(k) (FIRST/FOLLOW/ParsingTable) con parsing opzionale della stringa")
    ap.add_argument("--grammatica", "-g", required=True)
    ap.add_argument("--k", type=int, default=1)
    ap.add_argument("--out", "-o", required=True)
    ap.add_argument("--input", "-i", required=False, default=None,
                    help="Stringa di input (token separati da spazi, senza $). Se omessa, non viene eseguito il parsing.")
    ap.add_argument("--start", default=None, help="Simbolo iniziale (default: quello nel file grammatica)")
    ap.add_argument("--ricorsione", "-r", action="store_true", default=False, required=False, 
                help="Se presente, esegue rilevazione ed eliminazione della ricorsione sinistra prima dei calcoli/parsing.")
    ap.add_argument("--fattorizzazione", "-f", action="store_true", default=False, required=False,
                help="Se presente, fattorizza prefissi comuni (solo prefissi di lunghezza >= k).")

    args = ap.parse_args()

    G = base.parse_gramm_txt(args.grammatica)
    if args.start:
        G['s'] = args.start
    k = args.k
    base.controllo_preliminare(G['T'], G['N'], '', G['P'])
    G_prima_ric= copy.deepcopy(G)
    df_ricorsione = None
    df_fattorizzazione = None

    if args.ricorsione:
        G = base.controllo_e_risoluzione_ricorsione_sinistra(G)
        if G['P'] != G_prima_ric['P']:
            df_ricorsione = grammatica_diff_df(G_prima_ric, G)
        else:
            df_ricorsione = pd.DataFrame([{"Messaggio": "Nessuna ricorsione sinistra trovata."}])


    if args.fattorizzazione:
        G_prima_fat = copy.deepcopy(G)
        G = base.controllo_e_fattorizzazione_sinistra(G, k)
        if G['P'] != G_prima_fat['P']:
            df_fattorizzazione = grammatica_diff_df(G_prima_fat, G)
        else:
            df_fattorizzazione = pd.DataFrame([{"Messaggio": f"Nessuna fattorizzazione necessaria (soglia k={k})."}])
            
    F_map = base.insiemi_aus_builder(G, G['P'], k)
    follow_map = base.followk_map_builder(G, F_map, k)
    parsing_table = base.parsing_table_builder(G, F_map, follow_map, k)

    df_first_map = base.first_dict_to_df(F_map)
    df_follow = base.followk_builder(G, F_map, k)
    df_parsing = base.parsing_table_to_df(parsing_table, G['T'], k)

    first_col_name = [c for c in df_first_map.columns if "FIRST" in c.upper()][0]
    df_first_map[first_col_name] = df_first_map[first_col_name].apply(
        lambda cella: join_in_sringhe(dividi_oggetti(cella), mostra_eps=True)
    )
    follow_col_name = [c for c in df_follow.columns if "FOLLOW" in c.upper()][0]
    df_follow[follow_col_name] = df_follow[follow_col_name].apply(
        lambda cella: join_in_sringhe([x.replace(r"\$", "$") for x in dividi_oggetti(cella)], mostra_eps=False)
    )

    do_parse = args.input is not None and str(args.input).strip() != ""

    if do_parse:
        df_passi = None
        df_riassunto = None
        df_percorso = None

        
        esito, msg, trace, scelte = run_llk_parse_dfs(
            parsing_table=parsing_table,
            nonterminali=G['N'],
            start_symbol=G['s'] if not args.start else args.start,
            k=k,
            stringa_input=args.input
        )
        df_passi = pd.DataFrame(trace) if trace else pd.DataFrame([{"Messaggio": "Nessun tracciato disponibile."}])

        df_riassunto = pd.DataFrame([{
            "Esito": "ACCEPT" if esito else "REJECT",
            "Messaggio": msg,
            "MaxBacktrackDepth": MAX_BACKTRACK_DEPTH
        }])


        if scelte:
            df_percorso = pd.DataFrame(scelte)
        else:
            df_percorso = pd.DataFrame([{"Messaggio": "Nessuna cella ambigua incontrata (nessuna biforcazione)."}])


        def _write(writer):
            if df_ricorsione is not None:
                df_ricorsione.to_excel(writer, index=False, sheet_name='Ricorsione')
            if df_fattorizzazione is not None:
                df_fattorizzazione.to_excel(writer, index=False, sheet_name='Fattorizzazione')
            df_first_map.to_excel(writer, index=False, sheet_name='FIRST_k')
            df_follow.to_excel(writer, index=False, sheet_name='FOLLOW_k')
            df_parsing.to_excel(writer, index=False, sheet_name='ParsingTable')
            if df_riassunto is not None:
                df_riassunto.to_excel(writer, sheet_name="Riassunto", index=False)
            if df_passi is not None:
                df_passi.to_excel(writer, sheet_name="Passaggi_Parsing", index=False)
            if df_percorso is not None:
                df_percorso.to_excel(writer, sheet_name="Percorso_Scelto", index=False)

        written_path = salvatggio_excell(args.out, _write)
        print(f"✅ Esportato con parsing: {written_path}")
        print(f"   Esito parsing: {msg}")
    else:
        def _write(writer):
            if df_ricorsione is not None:
                df_ricorsione.to_excel(writer, index=False, sheet_name='Ricorsione')
            if df_fattorizzazione is not None:
                df_fattorizzazione.to_excel(writer, index=False, sheet_name='Fattorizzazione')
            df_first_map.to_excel(writer, index=False, sheet_name='FIRST_k')
            df_follow.to_excel(writer, index=False, sheet_name='FOLLOW_k')
            df_parsing.to_excel(writer, index=False, sheet_name='ParsingTable')

        written_path = salvatggio_excell(args.out, _write)
        print(f"✅ Esportato senza parsing: {written_path}")

if __name__ == "__main__":
    main()
