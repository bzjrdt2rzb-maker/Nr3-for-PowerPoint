# Nr3 for PowerPoint

Einfache Präsentationen mit **Live-Abstimmungen** – wie Mentimeter, aber komplett **im eigenen Netzwerk**.
Keine Cloud, kein Konto, keine Installation von Paketen: Nur Node.js wird benötigt.

## Funktionen

| Folientyp | Wofür |
|---|---|
| 📝 **Text-Folie** | Titel, Text, Aufzählungen, optional mit Bild |
| 🖼️ **Bild-Folie** | Bildschirmfüllendes Bild – z. B. eine aus PowerPoint exportierte Folie |
| 📊 **Abstimmung** | Multiple Choice (Einfach-/Mehrfachauswahl), als Balken- oder Kreisdiagramm |
| 🎚️ **Skala** | Bewertung 1–3 bis 1–10 mit Durchschnitt |
| ☁️ **Wortwolke** | Begriffe sammeln, häufige Wörter werden größer |
| 💬 **Freitext** | Antworten erscheinen als Pinnwand |
| 🙋 **Fragen (Q&A)** | Publikum stellt anonym Fragen und stimmt für die wichtigsten ab |

Außerdem:

- **QR-Code + 6-stelliger Code** auf jeder Frage-Folie – Teilnehmende brauchen nur ihr Handy
- **Ergebnisse live**, ohne Neuladen
- **Ergebnisse verbergen** bis zum Aufdecken (gut für Quiz-Fragen)
- **Abstimmung schließen**, Antworten zurücksetzen, unpassende Beiträge entfernen
- **PowerPoint-Folien importieren** (als Bilder) und Fragen dazwischen einfügen
- **Export als CSV** (öffnet direkt in Excel)
- 4 Designs (Hell, Dunkel, Blau, Grün), Notizen für die Moderation
- Mehrere Präsentations-Fenster bleiben synchron (z. B. Beamer + Laptop)

## Starten

1. **Node.js** (Version 18 oder neuer) installieren – <https://nodejs.org>.
   Ohne Admin-Rechte geht auch die „Windows Binary (.zip)“: entpacken und `node.exe` nutzen.
2. Diesen Ordner herunterladen.
3. Starten:
   - **Windows:** Doppelklick auf `start.bat`
   - **Mac/Linux:** `./start.sh` (oder `node server.js`)
4. Im Browser öffnet sich die Moderation: <http://localhost:3000/admin/>

Im Konsolenfenster steht, unter welcher Adresse die Teilnehmenden mitmachen (z. B. `http://192.168.1.23:3000`).
Diese Adresse steht auch automatisch auf jeder Frage-Folie, zusammen mit dem QR-Code.

> **Windows-Firewall:** Beim ersten Start fragt Windows evtl., ob Node.js im Netzwerk kommunizieren darf.
> Bitte für **„Private Netzwerke“ / Domänennetzwerk** erlauben, sonst können sich die Handys nicht verbinden.
> Falls die Freigabe per Richtlinie gesperrt ist, muss die IT den Port (Standard 3000) freigeben.

> **Handys im Firmen-WLAN:** Die Geräte müssen im **gleichen Netz** sein wie der Laptop.
> Gäste-WLANs sind oft vom Firmennetz getrennt – dann klappt die Verbindung nicht.

## Bedienung

1. **Neue Präsentation** anlegen, Folien hinzufügen. Alles wird automatisch gespeichert.
2. **Vorhandene PowerPoint verwenden:** In PowerPoint *Datei → Exportieren → Dateityp ändern → PNG* → „Alle Folien“.
   Im Editor auf **„PowerPoint importieren“** klicken und alle Bilder auswählen (oder in die Folienliste ziehen).
   Die Reihenfolge (Folie1, Folie2 … Folie10) wird automatisch richtig sortiert.
   Dann Abstimmungen an passender Stelle einfügen.
3. **▶ Präsentieren** – Tastenkürzel:

| Taste | Aktion |
|---|---|
| `→` `Leertaste` `Bild ↓` / Klick | Weiter (Presenter-Fernbedienungen funktionieren) |
| `←` `Bild ↑` | Zurück |
| `F` | Vollbild |
| `Q` | Großer QR-Code |
| `R` | Ergebnisse aufdecken / verbergen |
| `L` | Abstimmung schließen / öffnen |
| `B` | Schwarzer Bildschirm |
| `N` | Notizen |
| `?` | Hilfe |

Beiträge in Wortwolke, Freitext und Q&A lassen sich in der Präsentation per Maus entfernen
(Wort anklicken bzw. ✕ beim Überfahren), Fragen mit ✓ als beantwortet markieren.

### Zusammen mit PowerPoint präsentieren

Wenn du lieber direkt in PowerPoint bleibst: Öffne Nr3 im Browser in einem zweiten Fenster
und wechsle mit `Alt+Tab` zur Abstimmung. Oder nutze das PowerPoint-Add-in „Web Viewer“
und bette `http://localhost:3000/admin/present?id=<ID>&embed=1` ein (die ID steht in der Adresszeile des Editors).

## Sicherheit & Datenschutz

- Alle Daten bleiben **auf deinem Rechner** im Ordner `data/` (Präsentationen als JSON, Bilder in `data/uploads/`).
- Teilnehmende sind **anonym** (zufällige ID im Browser, damit man seine Stimme ändern kann).
- Die **Moderation** ist standardmäßig **nur auf dem Rechner möglich, auf dem der Server läuft** (`localhost`).
  Andere Geräte im Netz können nur abstimmen.
- Moderation von einem anderen Gerät (z. B. Tablet als Fernbedienung) erlauben:

  ```sh
  ADMIN_PASSWORD=geheim node server.js           # Mac/Linux
  set "ADMIN_PASSWORD=geheim" && node server.js  # Windows (cmd)
  ```

  Dann auf dem anderen Gerät `http://<IP>:3000/admin/login` öffnen.

## Einstellungen (Umgebungsvariablen)

| Variable | Standard | Bedeutung |
|---|---|---|
| `PORT` | `3000` | Port des Servers |
| `HOST` | `0.0.0.0` | Netzwerkschnittstelle |
| `ADMIN_PASSWORD` | – | Erlaubt Moderation von anderen Geräten |
| `PUBLIC_URL` | automatisch | Adresse für QR-Code/Teilnehmer-Link, falls die automatische Erkennung die falsche IP wählt, z. B. `http://10.1.2.3:3000` |
| `DATA_DIR` | `./data` | Speicherort der Daten |

## Technik

- `server.js` – Node.js-Server ohne Abhängigkeiten (HTTP + Server-Sent Events für Live-Updates)
- `public/` – Oberflächen: Moderation (`admin.html`, `editor.html`, `present.html`) und Teilnehmer (`join.html`)
- `public/vendor/qrcode.js` – QR-Code-Generator von Kazuhiko Arase (MIT-Lizenz)
