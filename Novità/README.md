# TB OPS — Google Apps Script

Questa cartella contiene il progetto Apps Script completo da associare al Foglio Google **TB OPS**. È una nuova implementazione della contabilità; la webapp locale in `backend/` e `frontend/` resta disponibile e non condivide automaticamente i dati con il Foglio Google.

## File del progetto

Tutti i file `.gs` e `appsscript.json` vanno nello **stesso** progetto Apps Script. `Refill.gs` è stato recuperato dal codice integrale conservato nel documento locale di ripartenza. `Codice.gs` mostra la versione v0.22, coerente con il modulo Sport a tre fasi.

I file `ImportaDati1.gs`, `ImportaDati2.gs` e `ImportaDati3.gs` contengono dati contabili storici reali. Trattare il repository come privato. Il file Excel originale resta locale e non viene caricato nel repository.

## Attivazione nel Foglio

1. Aprire il Foglio Google **TB OPS**, poi **Estensioni → Apps Script**.
2. Sostituire o creare nel progetto i file `.gs` con gli omonimi di questa cartella e salvare. Ogni modulo deve restare in un file separato.
3. Ricaricare il Foglio. Nel menu **Progetto**, creare solo le schede mancanti con le voci **Prepara ...**. Le schede esistenti non vengono sovrascritte.
4. Aggiungere gli utenti autorizzati nella scheda `UTENTI`, se necessario. La web app legge l'email dell'account Google con cui si accede.
5. Eseguire **Progetto → Importa storico Excel** solo dopo aver verificato le schede e dopo un backup del Foglio. Il comando salta le schede già popolate.
6. In Apps Script aprire **Distribuisci → Gestisci distribuzioni**, creare una **nuova versione** e distribuire la web app con esecuzione come **utente che accede**. L'URL pubblicato mostra la barra degli 11 moduli.

Non eseguire **Svuota dati moduli** su un Foglio con dati da conservare: elimina i dati di tutti i moduli elencati nel menu.

## Verifica locale

```sh
node --test tests/apps_script_integration.test.cjs
python3 -m pytest -q
```

La verifica locale controlla sintassi, navigazione, struttura dello storico e alcune riconciliazioni. Le operazioni Google, le formule del Foglio e la distribuzione richiedono un collaudo nel Foglio reale.
