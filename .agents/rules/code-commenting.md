---
trigger: always_on
description: Dauerhafte Pflichtregel für vollständige deutsche Code-Kommentierung (Datei-Header, Funktionen, Schleifen, Verzweigungen & Synchronhaltung bei Änderungen)
---

# Verbindliche Code-Kommentierungs-Richtlinie (Always On)

Für **jede** Code-Änderung, Neuerstellung oder Löschung in diesem Workspace gelten verbindlich folgende Anforderungen:

1. **Verständlichkeit für fremde Dritte:** Schreibe alle Code-Kommentare konsequent auf **Deutsch** und erkläre nicht nur das „Was“, sondern immer auch **wofür der Code da ist**, **welche Aufgabe er erfüllt**, **warum er wichtig ist** und **womit er zusammenhängt**.
2. **Vollständige Abdeckung:**
   - **Datei-Kopfkommentar:** Jede Quellcode-Datei startet (direkt unter einem ggf. vorhandenen Shebang `#!...`) mit einer kompakten Architektur-Einordnung und Querverweisen auf verbundene Dateien/Module.
   - **Funktionen, Methoden, Komponenten & Typ-Blöcke:** Jede Funktion, React-Komponente und zentrale Typdefinition erhält einen eigenen Doku-Kommentar (Zweck, Parameter, Rückgabe, Nebenwirkungen/Abhängigkeiten).
   - **Jede Schleife & wichtige Verzweigung:** Jede Schleife (`for`, `while`, `for..of`, `for..in`, `.map`, `.filter`, `.reduce`, `.forEach`) und jede wichtige `if/else`/`switch`/`try-catch`-Logik erhält einen direkt darüberstehenden Inline-Kommentar.
3. **Pflege bei Code-Änderungen:** Wenn Code gelöscht, ersetzt oder verschoben wird, passe alle betroffenen Kommentare sofort exakt an — es darf niemals veralteter oder fehlender Kommentarbestand entstehen.
4. **Sonderregel `install.ps1`:** PowerShell-Skripte wie `install.ps1` müssen **100 % reines ASCII ohne BOM** bleiben (im Kommentar `ae`/`oe`/`ue`/`ss` statt roher Umlaute verwenden), damit Windows PowerShell 5.1 sowohl über `irm | iex` als auch `-File` fehlerfrei läuft.
