# 📄 Analizzatore Documenti

**Sistema professionale di analisi documenti multi-formato con rilevamento automatico del tipo di file.**

Analizza PDF, DOCX, DOC, ODT e Pages estraendo statistiche complete, metadati, immagini e genera report PDF professionali.

---

## ✨ Caratteristiche

- 🎯 **Auto-detect formato** - Nessun comando da ricordare, basta il nome del file
- 📊 **Word-exact mode** - Conteggi accurati allineati a Microsoft Word
- 🔒 **Sicurezza** - Rileva automaticamente file corrotti o protetti da password
- 📑 **Report PDF** - Genera report professionali formattati
- 🔄 **Output JSON** - Integrazione facile con altri sistemi
- ✅ **Validazione** - Controlli automatici su struttura e metadati

---

## 🚀 Installazione

```bash
# Installa dipendenze
pip install -r requirements.txt
```

**Richiede**: Python 3.8+ • PyMuPDF • python-docx • odfpy • olefile • reportlab

---

## 💡 Uso Rapido

### Sintassi Semplificata (Auto-detect)

```bash
# Basta il nome del file - rileva automaticamente il formato!
python analizza.py documento.pdf
python analizza.py documento.docx
python analizza.py documento.odt
python analizza.py documento.doc
python analizza.py documento.pages
```

### Con Opzioni

```bash
# Salva output JSON
python analizza.py documento.docx -o analisi.json

# Disabilita word-exact mode
python analizza.py documento.docx --no-word-exact

# Modalità verbose
python analizza.py documento.pdf -v
```

### Genera Report PDF

```bash
# Report completo
python analizza.py report documento.docx -o report.pdf

# Da JSON esistente
python analizza.py report --from-json analisi.json -o report.pdf
```

---

## � Formati Supportati

### PDF ⭐⭐⭐⭐⭐
- ✅ Analisi completa testo, metadati, pagine
- ✅ Rilevamento colore per pagina (BW/Color)
- ✅ Sicurezza e permessi
- ✅ Lista immagini e font

### DOCX ⭐⭐⭐⭐⭐
- ✅ Word-exact mode (±3% rispetto a MS Word)
- ✅ Header, footer, note a piè, note di chiusura
- ✅ Metadati completi
- ✅ Controllo password e corruzione
- ✅ Immagini, font, stili, tabelle

### ODT ⭐⭐⭐⭐
- ✅ Word-exact mode con normalizzazione
- ✅ Header, footer, note
- ✅ Metadati da meta.xml
- ✅ Validazione struttura ODF

### DOC (Legacy) ⭐⭐
- ⚠️ Solo metadati (formato OLE)
- ✅ Controllo password e corruzione
- 💡 Raccomandazione: convertire in DOCX

### Pages ⭐⭐⭐
- ⚠️ Conteggi approssimativi (IWA parsing)
- ✅ Estrazione testo da formato proprietario
- ✅ Lista immagini
- 💡 Raccomandazione: esportare in DOCX/PDF

---

## 🔐 Controlli Sicurezza

### Password Protection
Rilevamento automatico file crittografati per tutti i formati:
```json
{
  "error": "File protetto da password",
  "is_password_protected": true
}
```

### File Corrotti
Verifica integrità ZIP/OLE e struttura:
```json
{
  "file_info": {
    "is_corrupted": true
  },
  "error": "File corrotto: dettagli errore"
}
```

**Controlli eseguiti**:
- DOCX: integrità ZIP + file essenziali (`[Content_Types].xml`, `word/document.xml`)
- DOC: validità formato OLE
- ODT: integrità ZIP + `content.xml`
- Pages: integrità ZIP + directory `Index/`
- PDF: apertura PyMuPDF

---

## 📄 Output JSON

### Esempio DOCX

```json
{
  "file_info": {
    "filename": "documento.docx",
    "format": "DOCX",
    "size_readable": "44.75 KB",
    "is_password_protected": false,
    "is_corrupted": false
  },
  "document_metadata": {
    "title": "Titolo Documento",
    "author": "Autore",
    "creation_date": "2026-01-01T10:00:00"
  },
  "content_stats": {
    "word_count": 1523,
    "character_count": 9847,
    "character_count_no_spaces": 8324,
    "paragraphs_count": 42,
    "tables_count": 2
  },
  "content_stats_method": "word_exact",
  "images": {
    "count": 3,
    "list": [...]
  },
  "fonts": ["Calibri", "Arial"],
  "validation": {
    "is_valid": true,
    "errors": [],
    "warnings": []
  }
}
```

---

## ⚙️ Word-Exact Mode

Modalità ottimizzata per allinearsi ai conteggi di Microsoft Word (default per DOCX/ODT).

**Cosa fa**:
- Include header, footer, footnotes, endnotes
- NBSP (U+00A0) → spazio normale
- Tab → spazio
- Collassa whitespace multipli
- Esclude commenti

**Attivazione**:
```bash
# ON (default)
python analizza.py documento.docx

# OFF
python analizza.py documento.docx --no-word-exact
```

**Tracking**: campo `content_stats_method` indica metodo usato (`word_exact`, `xml_aggregated`, `body_fallback`, `odt_word_exact`, `pages_iwa_extraction`)

---

## 🛠️ Esempi Avanzati

### Batch Processing

```bash
# Analizza tutti i DOCX nella directory
for file in *.docx; do
  python analizza.py "$file" -o "${file%.docx}.json"
done
```

### PowerShell

```powershell
# Analizza tutti i documenti
Get-ChildItem *.docx | ForEach-Object {
    python analizza.py $_.Name -o "$($_.BaseName)_analisi.json"
}
```

### Integrazione Python

```python
from analizzatore_documenti import analizza_documento
from analizzatore_json import analizza_pdf_per_json

# Analizza documento
result = analizza_documento("file.docx", word_exact=True)
print(f"Parole: {result['content_stats']['word_count']}")

# Analizza PDF
pdf_data = analizza_pdf_per_json("file.pdf")
print(f"Pagine: {pdf_data['page_count']}")
```

### Validazione in CI/CD

```bash
#!/bin/bash
python analizza.py documento.docx -o analysis.json

# Verifica validità
if grep -q '"is_valid": false' analysis.json; then
  echo "Documento non valido!"
  exit 1
fi
```

---

## 📁 Struttura Progetto

```
progetto_analisi_pdf/
├── analizza.py                    # Entrypoint principale
├── analizzatore_documenti.py      # Core DOCX/ODT/DOC/Pages
├── analizzatore_json.py           # Core PDF
├── genera_report_documento.py     # Generazione report
├── genera_report_pdf.py           # Utilità report
├── requirements.txt               # Dipendenze
├── README.md                      # Documentazione
│
├── analyzers/                     # Package analizzatori
│   ├── pdf_analyzer.py
│   └── doc_analyzer.py
│
└── cli/                          # CLI con auto-detect
    └── analizza.py
```

---

## 🆘 Troubleshooting

### "Libreria X non installata"
```bash
pip install -r requirements.txt --upgrade
```

### File corrotto/protetto
- Verifica il file in Word/LibreOffice
- Rimuovi password se presente
- Esporta nuovamente

### Conteggi non corrispondono a Word
- Assicurati che word-exact sia attivo (default)
- Verifica: `grep content_stats_method output.json`
- Differenze minime sono normali (±3%)

### Pages: "Conteggi approssimativi"
È normale, il formato IWA è proprietario. Esporta in DOCX per analisi accurata.

---

## 📝 Changelog

**2026-01-07** - v1.0
- ✨ Auto-detect formato (nessun subcommand richiesto)
- ✨ Word-exact mode default per DOCX/ODT
- ✨ Supporto completo Pages (IWA parsing)
- ✨ Controlli password/corruzione tutti i formati
- ✨ CLI unificata con esempi nel help
- 🔧 Refactoring in package modulari
- 📊 Tracking metodo conteggio in JSON
- 🔒 Validazione strutturata con errors/warnings

---

## 📄 Licenza

Questo progetto è rilasciato sotto [MIT License](LICENSE).

---

**Analizzatore Documenti** • Versione 1.0 • Gennaio 2026
