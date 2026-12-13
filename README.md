# 🖨️ PrintFlow

PrintFlow è una semplice applicazione desktop per Windows che permette di organizzare e stampare in sequenza file PDF e documenti Word.

## ✨ Funzionalità

- 📄 Aggiunta di file `.pdf`, `.doc` e `.docx` a una coda di stampa.
- ↕️ Riordino dei file e rimozione di quelli non più necessari.
- 🖨️ Selezione di una stampante installata nel sistema.
- 📑 Stampa di tutti i file nell'ordine mostrato nell'elenco.
- 💾 Salvataggio della coda in `printflow_files.json` nella cartella da cui viene avviata l'applicazione.

## 🔧 Requisiti

- 🪟 Windows.
- 🐍 Python 3 con Tkinter disponibile.
- 📦 I pacchetti Python `ttkbootstrap` e `pywin32`.
- 📝 Microsoft Word installato per stampare file `.doc` e `.docx`.
- 📕 Per i PDF, un'applicazione associata in Windows in grado di gestire la stampa del file.

## 🚀 Installazione e avvio

Apri un terminale nella cartella del progetto e crea un ambiente virtuale:

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
```

Installa le dipendenze e avvia l'applicazione:

```powershell
py -m pip install ttkbootstrap pywin32
py main.py
```

## 📚 Uso

1. Scegli la stampante dal menu in alto.
2. Seleziona **Aggiungi file** e scegli i documenti da inserire nella coda.
3. Seleziona un elemento e usa i pulsanti ▲ e ▼ per modificarne l'ordine; con il clic destro puoi rimuoverlo.
4. Premi **Stampa tutti** per inviare i documenti alla stampante.

> 💡 La coda contiene i percorsi dei file, non copie dei documenti. Se un file viene spostato o eliminato, potrebbe non essere più disponibile per la stampa.

---

## 📄 Licenza

Questo progetto è distribuito con licenza **GNU General Public License v3.0 (GPL-3.0)** — vedi il file [`LICENSE`](LICENSE) per i dettagli.

---

## ⚠️ Disclaimer

Il software è fornito **"così come sono" (*as is*)**, senza alcuna garanzia, esplicita o implicita, di corretto funzionamento, compatibilità o idoneità a uno scopo specifico.

L'autore e i contributori non assumono alcuna responsabilità per eventuali danni diretti o indiretti, perdite di dati o problemi di stampa derivanti dall'utilizzo dell'applicazione.