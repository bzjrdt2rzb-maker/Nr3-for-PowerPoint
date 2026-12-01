# Nr3 for PowerPoint

Präsentationen mit **Live-Abstimmungen** – wie Mentimeter, direkt im Browser.
Keine Installation, kein Konto: einfach den Link öffnen.

- **Mitmachen (Publikum):** https://bzjrdt2rzb-maker.github.io/Nr3-for-PowerPoint/
- **Präsentieren (Studio):** https://bzjrdt2rzb-maker.github.io/Nr3-for-PowerPoint/studio.html

## So funktioniert's

1. **Studio öffnen** und **„PowerPoint öffnen“** klicken (oder die Datei ins Fenster ziehen).
   - **PDF** → Folien sehen **exakt wie das Original** aus. In PowerPoint: *Datei → Speichern unter → PDF*.
   - **.pptx** → Titel, Texte, Tabellen, Bilder und **Sprechernotizen** werden als bearbeitbare Folien übernommen (Design weicht ab).
   - Bilder (PNG/JPG) → je ein Bild pro Folie.
2. Im Editor **Abstimmungen** zwischen die Folien setzen.
3. **▶ Präsentieren** – dabei wird ein **Raum mit 4-stelligem Code** geöffnet (wie bei einem Mehrspieler-Spiel).
4. Das Publikum scannt den **QR-Code** auf der Folie oder öffnet den Link und gibt den **Raumcode** ein.
5. Ergebnisse erscheinen live; am Ende als **CSV (Excel)** herunterladen.

## Folientypen

| Typ | Wofür |
|---|---|
| 📝 Text-Folie | Titel, Text, Aufzählungen, optional mit Bild |
| 🖼️ Bild-Folie | Bildschirmfüllend, z. B. importierte PowerPoint-Folie |
| 📊 Abstimmung | Multiple Choice (Einfach-/Mehrfachauswahl), Balken- oder Kreisdiagramm |
| 🎚️ Skala | Bewertung 1–3 bis 1–10 mit Durchschnitt |
| ☁️ Wortwolke | Begriffe sammeln, häufige Wörter werden größer |
| 💬 Freitext | Antworten als Pinnwand |
| 🙋 Fragen (Q&A) | Publikum stellt anonym Fragen und stimmt für die wichtigsten ab |

Außerdem: Ergebnisse verbergen bis zum Aufdecken (Quiz), Abstimmung schließen, Beiträge moderieren,
Notizen, 4 Designs, Tastenkürzel (`?` im Präsentationsmodus).

## Tastenkürzel im Präsentationsmodus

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

## Gut zu wissen

- **Das Präsentations-Fenster ist der Raum.** Solange es offen ist, können alle mitmachen.
  Lädst du es neu, bleibt der Raumcode gleich und die Handys verbinden sich automatisch wieder.
- **Gespeichert wird nur in deinem Browser** (auch die Ergebnisse). Mit **„Datei sichern“** erhältst du eine
  `.nr3`-Datei für die Sicherung oder einen anderen Rechner; über „Gesicherte Datei öffnen“ lädst du sie wieder.
- **Verbindung:** Wie beim Mehrspieler-Raum im Spiel verbinden sich die Handys per WebRTC **direkt** mit dem
  Präsentations-Fenster. Der öffentliche Dienst **PeerJS** (0.peerjs.com) hilft nur beim Verbindungsaufbau –
  Folien, Fragen und Antworten laufen nicht darüber. Am zuverlässigsten klappt es, wenn alle im **gleichen Netz** sind.
- Teilnehmende sind **anonym** (zufällige ID im Browser, damit man seine Stimme ändern kann).
- Animationen und Videos aus PowerPoint werden nicht übernommen.
- Alte `.ppt`-Dateien bitte in PowerPoint als `.pptx` oder PDF speichern.

## Technik

Reine statische Webseite (GitHub Pages), kein Server:

- `index.html` – Teilnehmer (Raumcode eingeben, abstimmen)
- `studio.html` – Übersicht der Präsentationen
- `editor.html` – Folien bearbeiten
- `present.html` – Präsentationsmodus und Raum
- `assets/` – gemeinsame Logik: Speicher (IndexedDB), Import (PPTX/PDF), Live-Raum
- `vendor/` – PeerJS (MIT), pdf.js (Apache 2.0), QR-Code-Generator von Kazuhiko Arase (MIT)
