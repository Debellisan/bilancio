# Bilancio del giorno

App per smartphone che registra gli alimenti mangiati pasto per pasto e confronta i totali del giorno con gli obiettivi (calorie, proteine, carboidrati, zuccheri, grassi, saturi, fibra, colesterolo, alcol). Si installa sulla schermata Home di iPhone e Android, si usa anche senza connessione e conserva i dati solo nel telefono. Lo storico si esporta in Excel.

## Che cosa fa la versione 1

- importa dal file Excel del Bilancio gli alimenti con i valori per 100 g, la colonna In casa, gli obiettivi e i giorni già compilati;
- aggiunge e toglie alimenti per pasto, con ricerca, alimenti usati di recente, filtro «Solo in casa» e i grammi ancora disponibili prima di superare calorie, saturi, zuccheri o colesterolo;
- mostra il riepilogo del giorno con le regole e i colori del foglio Excel (verde in regola, giallo da completare o vicino al limite, rosso superato) e il bonus di calorie del tapis roulant;
- gestisce l'elenco degli alimenti: In casa, valori, alimenti nuovi;
- esporta in Excel il riepilogo dei giorni, lo storico con una riga per alimento mangiato, l'elenco degli alimenti e un foglio per giorno, oltre a una copia di sicurezza completa da ripristinare su un altro telefono.

## Che cosa aggiunge la versione 2

- punteggio dei trigliceridi con le cinque voci del foglio Excel (alcol, zuccheri, calorie oltre l'obiettivo, carboidrati a cena, fibra) e ora di cena, da cui dipende il limite dei carboidrati serali;
- consigli per ogni valore presi dal foglio Consigli, con i grammi dei primi tre alimenti adatti segnati in casa e il loro abbinamento;
- controllo degli abbinamenti per pasto (ossalati con calcio, legumi e verdure a foglia con vitamina C, caffè lontano), con l'avviso dentro il pasto; i gruppi si modificano nella scheda di ogni alimento;
- media del colesterolo degli ultimi 7 giorni sotto il valore del giorno;
- grafici dello storico per 14, 30 o 90 giorni: calorie, grassi saturi, fibra, colesterolo e trigliceridi, con il dettaglio di ogni giorno al tocco della barra;
- importazione a scelta: alimenti con In casa, obiettivi, giorni mancanti, consigli e abbinamenti.

Verificata sui 17 giorni del file Excel: trigliceridi, consigli, abbinamenti e ora di cena coincidono (182 confronti). Fanno eccezione gli alimenti suggeriti, che nell'Excel non compaiono per un difetto della formula AGGREGATE.

## Pubblicazione gratuita su GitHub Pages

1. Su github.com, «New repository»: nome `bilancio`, visibilità Public (il codice non contiene dati personali, che restano nel telefono).
2. Nella pagina del repository, «uploading an existing file»: trascinare tutto il contenuto di questa cartella, comprese le sottocartelle `lib` e `icone`, poi «Commit changes».
3. «Settings», poi «Pages»: in «Branch» scegliere `main` e `/ (root)`, poi «Save».
4. Dopo uno o due minuti l'app risponde all'indirizzo `https://NOMEUTENTE.github.io/bilancio/`.

Per una versione nuova si caricano di nuovo i file modificati; il telefono la riceve alla prima apertura con la connessione.

## Installazione

- **iPhone**: aprire l'indirizzo in Safari, tasto Condividi, «Aggiungi alla schermata Home». Va aperta sempre dall'icona: così Safari non cancella i dati anche dopo settimane senza uso.
- **Android**: aprire l'indirizzo in Chrome, menu, «Installa app» o «Aggiungi a schermata Home».

## Primo avvio

Il file `Bilancio del giorno.xlsx` deve essere raggiungibile dal telefono, per esempio salvato in File (iCloud Drive o OneDrive) dopo esserselo inviato per mail. Nell'app: «Carica il file Excel». Un'importazione successiva aggiorna alimenti, In casa e obiettivi, aggiunge solo i giorni ancora vuoti nell'app e conserva gli alimenti creati nell'app.

## Copie di sicurezza

I dati sono nella memoria del browser del telefono. Dal pannello Dati, «Salva una copia di sicurezza» crea un file `.json` da conservare in File, OneDrive o nella mail; «Ripristina una copia» lo ricarica, anche su un altro telefono. L'app ricorda di salvarne una dopo 7 giorni.

## Licenze

Codice con licenza MIT (file `LICENSE`). La lettura e la scrittura dei file Excel usano SheetJS Community Edition 0.20.3, licenza Apache 2.0 (`lib/LICENSE-sheetjs.txt`).
