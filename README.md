# FinancePlus - App 07_07 Streamlit

Cartella pronta per GitHub e Streamlit Cloud.

## Cosa contiene

- `app.py` - file unico Streamlit/Python dell'app FinancePlus App 07_07.
- `requirements.txt` - librerie Python necessarie.
- `packages.txt` - pacchetti Linux utili per OCR su Streamlit Cloud.
- `.streamlit/config.toml` - tema grafico blu/rame e dimensione upload.
- `docs/` - guida PDF e immagini illustrative.
- `sample_upload/` - cartella vuota dove puoi mettere file di test.

## Avvio locale

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Pubblicazione su Streamlit Cloud

1. Crea un repository GitHub.
2. Carica tutti i file presenti in questa cartella.
3. Vai su Streamlit Cloud.
4. Seleziona il repository.
5. Come file principale indica:

```text
app.py
```

6. Avvia il deploy.

## Uso operativo

1. Apri **Nuovo / Modifica Cliente** e crea l'anagrafica.
2. Vai su **Importa Documenti**.
3. Carica file singoli, multipli o uno ZIP con sottocartelle.
4. Usa **Cerca Azienda** per visualizzare tutti i documenti/email collegati.
5. Usa **SCARICA TUTTO** per creare lo ZIP del fascicolo.
6. Usa **Report Cliente 360** per generare il report PDF/HTML.

## Nota importante su cartelle e sottocartelle

Su Streamlit Cloud non si può selezionare direttamente una cartella del PC.
La soluzione corretta è comprimere la cartella in `.zip` e caricare lo ZIP.
L'app legge anche le sottocartelle contenute nello ZIP.

## Dati creati dall'app

L'app crea automaticamente la cartella:

```text
financeplus_app_07_07_data/
```

Al suo interno salva:

- database SQLite;
- cartelle cliente;
- documenti catalogati;
- email `.eml`;
- report.

## Consiglio per uso professionale

Per uso multiutente stabile, spostare il database da SQLite a PostgreSQL e collegare l'archivio a Google Drive, pCloud o storage aziendale.
