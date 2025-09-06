import argparse
import pandas as pd
import llk as base
import os, time
import pandas as pd
import copy

# python llk_parser_stringhe.py --grammatica grammar_esempio.txt --k 2 --out risultato.xlsx  --input "a a b c" --start S -r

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

def run_llk_parse(parsing_table: dict, nonterminali: set[str], start_symbol:str, k:int, stringa_input:str)-> {bool, str, list[dict]}:
    """
    Esegue il parsing LL(k) di una stringa usando una tabella di parsing.

    Algoritmo
    ---------
    Simula lo stack-based LL(k):
      - Stack iniziale: ["$", start_symbol]
      - Input: token della stringa separati da spazi seguiti da "$"
      - A ogni passo:
        * X = top dello stack, a = simbolo corrente dell'input, la = prossimo_look(input, pos, k)
        * Se X è terminale:
            - se X == a: "match", pop di X e avanzamento dell'input
            - altrimenti: errore
        * Se X è non terminale:
            - seleziona la produzione da M[X, la] (parsing_table)
            - se la cella è vuota: errore
            - se contiene più di una produzione: errore di ambiguità
            - altrimenti espande X spingendo sullo stack il corpo (in ordine inverso)
      - Accetta quando sia lo stack sia l’input sono a "$".

    Assunzioni
    ----------
    - `parsing_table` è una tabella LL(k) deterministica del tipo:
        { nonterminale: { lookahead: [ "A -> α" ] } }
      (la cella contiene una lista con esattamente una produzione testuale).
    - `prossimo_look(stream, pos, k)` e `normalizzazione_cp(...)` sono funzioni di utilità
      disponibili nel modulo chiamante.

    Parametri
    ---------
    parsing_table : dict
        Tabella di parsing LL(k): M[A][lookahead] -> lista di produzioni testuali.
    nonterminali : set[str]
        Insieme dei non terminali della grammatica (per distinguere terminali/non terminali).
    start_symbol : str
        Simbolo iniziale della grammatica.
    k : int
        Lookahead (numero massimo di simboli considerati in `la`).
    stringa_input : str
        Input da analizzare: token separati da spazi (senza "$").

    Ritorna
    -------
    (bool, str, list[dict])
        - esito : True se "ACCEPT", False altrimenti
        - messaggio : "ACCEPT" oppure descrizione dell'errore
        - trace : lista di passi per il tracciamento, ciascuno con:
            {
              "Passo": int,
              "Stack": str,        # contenuto dello stack (top a sinistra)
              "Input": str,        # input residuo (dal token corrente)
              "Azione": str        # es. "Match a" oppure "A → α [key=la]" o messaggio errore
            }

    Errori gestiti
    --------------
    - Stack termina prima dell’input ("Errore: stack finito ma input non consumato").
    - Mismatch su terminale ("Errore: atteso 'X', trovato 'a'").
    - Cella vuota nella tabella ("Errore: cella vuota per (X, la)").
    - Ambiguità nella tabella ("Errore: ambiguità in tabella per (X, la) ...").
    """
    stream = [t for t in stringa_input.strip().split() if t] + ["$"]
    stack = ["$", start_symbol]
    pos = 0
    passo = 0
    trace = []

    def stack_str(): return " ".join(reversed(stack))
    def input_rest(): return " ".join(stream[pos:])

    while True:
        passo += 1
        X = stack[-1]
        a = stream[pos]
        la = prossimo_look(stream, pos, k)

        if X == "$":
            if a == "$":
                trace.append({"Passo": passo, "Stack": stack_str(), "Input": input_rest(), "Azione": "ACCEPT"})
                return True, "ACCEPT", trace
            msg = "Errore: stack finito ma input non consumato"
            trace.append({"Passo": passo, "Stack": stack_str(), "Input": input_rest(), "Azione": msg})
            return False, msg, trace

        if X not in nonterminali:
            if X == a:
                stack.pop()
                pos += 1
                trace.append({"Passo": passo, "Stack": stack_str(), "Input": input_rest(), "Azione": f"Match {a}"})
            else:
                msg = f"Errore: atteso '{X}', trovato '{a}'"
                trace.append({"Passo": passo, "Stack": stack_str(), "Input": input_rest(), "Azione": msg})
                return False, msg, trace
            continue
        
        riga = parsing_table.get(X, {})
        if la not in riga:
            msg = f"Errore: cella vuota per ({X}, {la})"
            trace.append({"Passo": passo, "Stack": stack_str(), "Input": input_rest(), "Azione": msg})
            return False, msg, trace

        cella_cp = riga[la]

        if isinstance(cella_cp, (list, tuple)) and len(cella_cp) > 1:
            msg = (f"Errore: ambiguità in tabella per ({X}, {la}). "
                   f"Produzioni: {', '.join(map(str, cella_cp))}")
            trace.append({"Passo": passo, "Stack": stack_str(), "Input": input_rest(), "Azione": msg})
            return False, msg, trace

        corpo_produzione = cella_cp[0] if isinstance(cella_cp, (list, tuple)) else cella_cp
        prod_symbols = normalizzazione_cp(corpo_produzione)
        action = f"{X} → {' '.join(prod_symbols) if prod_symbols else 'ε'} [key={la}]"

        stack.pop()
        for sym in reversed(prod_symbols):
            stack.append(sym)
        trace.append({"Passo": passo, "Stack": stack_str(), "Input": input_rest(), "Azione": action})

def teste_con_lr_imm(G) -> set[str]:
    """
    Restituisce l'insieme dei non terminali che presentano
    ricorsione sinistra immediata nella grammatica.

    Algoritmo:
      - Per ogni produzione A → α di ciascun non terminale A:
        * Se il primo simbolo di α è proprio A, allora A ha
          ricorsione sinistra immediata.
      - Colleziona tutti i non terminali che soddisfano la condizione.

    Parametri
    ----------
    G : dict
        Grammatica rappresentata come dizionario con chiave 'P'
        (produzioni), nel formato { A: [[sym1, sym2, ...], ...] }.

    Ritorna
    -------
    set[str]
        Insieme dei non terminali che hanno ricorsione sinistra immediata.

    Esempio
    -------
    Se la grammatica contiene:
        A → A a | b
        B → c
    allora la funzione restituisce { "A" }.
    """
    teste = set()
    P = G['P']
    for A, prods in P.items():
        for prod in prods:
            if prod and prod[0] == A:
                teste.add(A)
                break
    return teste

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
      - (Opzionale) Se specificato il flag -r/--ricorsione, rileva ed elimina
        la ricorsione sinistra e costruisce una tabella comparativa prima/dopo.
      - Esegue controlli preliminari di coerenza sulla grammatica.
      - Calcola gli insiemi FIRST_k e FOLLOW_k.
      - Costruisce la tabella di parsing LL(k).
      - (Opzionale) Se fornita una stringa di input, esegue il parsing step-by-step
        e genera un tracciato dettagliato dell’analisi.

    Output:
      - Tutti i risultati vengono esportati in un file Excel (.xlsx) con fogli distinti:
        * 'Grammatica'   (solo se è stata eliminata la ricorsione sinistra)
        * 'FIRST_k'      insiemi FIRST_k
        * 'FOLLOW_k'     insiemi FOLLOW_k
        * 'ParsingTable' tabella di parsing
        * 'Riassunto'    esito del parsing (solo se viene fornita una stringa)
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
        Se presente, abilita rilevamento e eliminazione della ricorsione sinistra.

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
    args = ap.parse_args()

    G = base.parse_gramm_txt(args.grammatica)
    if args.start:
        G['s'] = args.start
    k = args.k
    
    G_prima = copy.deepcopy(G)
    if args.ricorsione:
        G = base.controllo_e_risoluzione_ricorsione_sinistra(G)
        df_grammatica = grammatica_diff_df(G_prima, G)
    else:
        df_grammatica = None

    base.controllo_preliminare(G['T'], G['N'], '', G['P'])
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
        accepted, msg, trace = run_llk_parse(parsing_table, set(G['N']), G['s'], k, args.input)
        df_trace = pd.DataFrame(trace)
        df_summary = pd.DataFrame([{
            "Input": args.input, "k": k, "Start": G['s'],
            "Esito": "ACCEPT" if accepted else "REJECT",
            "Messaggio_ERR": msg
        }])

        def _write(writer):
            if df_grammatica is not None:
                df_grammatica.to_excel(writer, index=False, sheet_name='Grammatica')
            df_first_map.to_excel(writer, index=False, sheet_name='FIRST_k')
            df_follow.to_excel(writer, index=False, sheet_name='FOLLOW_k')
            df_parsing.to_excel(writer, index=False, sheet_name='ParsingTable')
            df_summary.to_excel(writer, index=False, sheet_name='Riassunto')
            df_trace.to_excel(writer, index=False, sheet_name='Passaggi_Parsing')

        written_path = salvatggio_excell(args.out, _write)
        print(f"✅ Esportato con parsing: {written_path}")
        print(f"   Esito parsing: {msg}")
    else:
        def _write(writer):
            if df_grammatica is not None:
                df_grammatica.to_excel(writer, index=False, sheet_name='Grammatica')
            df_first_map.to_excel(writer, index=False, sheet_name='FIRST_k')
            df_follow.to_excel(writer, index=False, sheet_name='FOLLOW_k')
            df_parsing.to_excel(writer, index=False, sheet_name='ParsingTable')

        written_path = salvatggio_excell(args.out, _write)
        print(f"✅ Esportato senza parsing: {written_path}")

if __name__ == "__main__":
    main()
