# FinancePlus 360 LITE PRO

Versione ridotta e migliorata del file `FinancePlus_360_SCROLLBAR_LOGO_PDF`.

## Cosa cambia

- File molto piu leggero: niente logo enorme in Base64 e niente patch duplicate.
- Dashboard pulita con grafica FinancePlus.
- Moduli centrali mantenuti:
  - Nuovo Cliente
  - Elenco Clienti / Scheda 360
  - Documenti con anteprima e anti-duplicati SHA256
  - Richieste operative con semaforo
  - Collaboratori
  - Mail e allegati con piu caselle salvate
  - Valutazione bancaria con score/rating/importo massimo stimato
  - Report PDF
  - Archivio locale e backup database
- Archivio e database salvati in `~/FinancePlus_360_LITE_PRO`.
- Configurazione mail salvata, quindi non va reinserita ogni volta.

## Installazione

```bash
pip install reportlab pypdf
python FinancePlus_360_LITE_PRO.py
```

## Note mail

Per Gmail/Outlook/Aruba usa preferibilmente una password app del provider.
La password viene salvata localmente nel database SQLite dell'app.
