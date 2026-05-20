# PS Meran — Statistik Web-App

## Was ist das?

Eine Web-App mit zwei Seiten:

| URL | Wer | Was |
|-----|-----|-----|
| `https://ps-meran.onrender.com` | Alle | Statistik ansehen |
| `https://ps-meran.onrender.com/upload` | Du | Excel hochladen & aktualisieren |

---

## Einmalige Einrichtung (~20 Minuten)

### 1. GitHub Repository erstellen

1. https://github.com → "+ New repository"
2. Name: `ps-meran` → **Public** → "Add a README" → "Create repository"
3. Alle Dateien hochladen:
   - `app.py`, `parser.py`, `requirements.txt`, `render.yaml`
   - Ordner `templates/` mit `stats.html` und `upload.html`

### 2. Render.com (kostenloses Hosting)

1. https://render.com → kostenlos registrieren
2. "New +" → "Web Service" → GitHub verbinden → Repository auswählen
3. Einstellungen kommen automatisch aus `render.yaml`
4. "Create Web Service" → nach 2–3 Min. ist die URL fertig

---

## Wöchentliches Update (2 Minuten)

1. Excel in Microsoft 365 öffnen → ··· → Kopie senden → Auf diesem Gerät speichern
2. `https://ps-meran.onrender.com/upload` öffnen
3. Datei auswählen → "Hochladen & Aktualisieren"
4. Fertig — alle sehen sofort die neue Version

---

## Hinweis: Daten bei Neustart

Render startet den Server nach ~15 Min. Inaktivität neu (Free Plan).
Danach einfach kurz neu hochladen. Oder auf einen bezahlten Plan upgraden.
