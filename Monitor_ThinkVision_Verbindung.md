# Lenovo ThinkVision Monitor – USB-C Verbindung einrichten (Windows 10/11)

## Problem
Monitor wird über USB-C angeschlossen, aber Windows erkennt ihn nicht.

---

## Schritt 1: Kabel und Anschluss prüfen

- USB-C-Kabel muss **Videosignal unterstützen** (nicht jedes USB-C-Kabel überträgt Video)
- Am Laptop: Prüfen ob der USB-C-Anschluss **Thunderbolt** oder **DisplayPort Alt Mode** unterstützt
  - Thunderbolt-Anschlüsse haben ein Blitz-Symbol ⚡ daneben
  - Normaler USB-C ohne Video-Funktion funktioniert nicht für Monitor
- Anderes USB-C-Kabel oder anderen Anschluss am Laptop ausprobieren

---

## Schritt 2: Windows Erkennung erzwingen

1. **Windows-Taste + P** drücken → "Duplizieren" oder "Erweitern" wählen
2. Falls nichts erscheint:
   - Rechtsklick auf Desktop → **Anzeigeeinstellungen**
   - Scrollen zu "Mehrere Anzeigen"
   - Auf **"Erkennen"** klicken

---

## Schritt 3: Treiber aktualisieren

### Grafiktreiber:
1. Rechtsklick auf **Start** → **Geräte-Manager**
2. **Grafikkarten** aufklappen
3. Rechtsklick auf die Grafikkarte → **Treiber aktualisieren** → "Automatisch suchen"

### USB-C / Thunderbolt-Treiber:
1. Im Geräte-Manager: **Universal Serial Bus Controller** aufklappen
2. Thunderbolt-Eintrag suchen → Treiber aktualisieren
3. Alternativ: Auf der Lenovo-Website den neuesten Treiber für den Laptop herunterladen

---

## Schritt 4: Monitor-Einstellungen prüfen

Am ThinkVision-Monitor selbst:
1. **Eingangsquelle** (Input Source) manuell auf **USB-C** stellen
   - Taste an der Unterseite/Seite des Monitors drücken → Menü öffnen
   - Input → USB-C auswählen
2. Monitor aus- und wieder einschalten

---

## Schritt 5: Windows Energie-Einstellungen

USB-C-Anschlüsse können durch Energiesparmodus deaktiviert werden:

1. **Geräte-Manager** öffnen
2. **Universal Serial Bus Controller** → USB-Root-Hub → Rechtsklick → Eigenschaften
3. Tab **Energieverwaltung** → Häkchen bei "Computer darf Gerät ausschalten" **entfernen**
4. Wiederholen für alle USB-Root-Hub Einträge

---

## Schritt 6: Neustart-Sequenz

Falls nichts hilft:
1. Monitor **ausschalten**
2. USB-C-Kabel **abziehen**
3. Laptop **neu starten**
4. Nach dem Neustart: Monitor einschalten, dann USB-C-Kabel anschliessen

---

## Schritt 7: DisplayLink-Treiber (falls USB-C-Hub verwendet)

Falls der Monitor über einen **Dock/Hub** angeschlossen ist:
- DisplayLink-Treiber herunterladen: [displaylink.com/downloads](https://www.synaptics.com/products/displaylink-graphics)
- Installieren und neu starten

---

## Hilfreiche Windows-Befehle (PowerShell als Administrator)

```powershell
# Alle angeschlossenen Displays anzeigen
Get-PnpDevice -Class Monitor

# Grafikkarten-Info
Get-WmiObject Win32_VideoController | Select-Object Name, Status

# USB-Geräte auflisten
Get-PnpDevice -Class USB
```

---

## Kontakt Support
Falls das Problem weiterhin besteht:
- Lenovo Support: support.lenovo.com
- Modellnummer des ThinkVision prüfen (auf der Rückseite des Monitors)
