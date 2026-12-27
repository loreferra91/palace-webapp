# Palace Frontend

Frontend statico della webapp gestionale Palace.

## Avvio

Avvia il backend e servi la cartella frontend tramite HTTP. Dalla radice del progetto puoi usare il launcher `Avvia Palace.command` su macOS o `Avvia Palace Windows.cmd` su Windows. Per avviare soltanto il frontend:

```sh
python3 -m http.server 5173 --directory frontend
```

Poi visita `http://localhost:5173`. Il backend deve essere raggiungibile su `http://127.0.0.1:8000`. L'apertura diretta con `file://` non consente le chiamate API per via della configurazione CORS.

## Contenuto

- Navigazione completa secondo la mappa comparti richiesta.
- Login personale collegato al backend, senza accesso demo automatico.
- Dashboard Conta Cassa, form operativi, tabelle e filtri Master Log.
- Layout responsive per desktop, tablet e mobile.
