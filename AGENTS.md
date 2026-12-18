# Dauerhafte Code-Kommentierungs-Regel (Kontakt-Import)

Diese Regel gilt ab sofort **immer und dauerhaft** für jede Aufgabe in diesem Repository:

1. **Datei-Header (Architektur-Überblick):** Jede Code-Datei (`*.ts`, `*.tsx`, `*.mjs`, `*.cjs`, `*.ps1`, `*.sh`) beginnt (bei Skripten direkt nach einem Shebang `#!/...`) mit einem klaren deutschen Kommentar-Header, der Zweck, Aufgaben, Wichtigkeit und Zusammenhänge zu anderen Modulen erklärt.
2. **Funktionen, Komponenten & Typen:** Jede Funktion, Klasse, React-Komponente sowie zentrale Schnittstellen/Typen erhalten einen verständlichen deutschen Kommentar zu Zweck, Bedeutung, Parametern, Rückgabewert und Abhängigkeiten.
3. **Schleifen & Verzweigungen:** Jede Schleife (`for`, `for..of`, `for..in`, `while`, `.map`, `.filter`, `.reduce`, `.forEach`) und jede nicht-triviale Bedingung/Verzweigung erhält einen klaren deutschen Inline-Kommentar („was passiert hier und warum?“), sodass ein fremder Dritter den Code direkt verstehen und weiterbearbeiten kann.
4. **Synchronhaltung bei jeder Änderung:** Wird bei künftigen Aufgaben Code geändert, erweitert oder gelöscht, müssen die zugehörigen Kommentare immer sofort mitangepasst bzw. bereinigt werden. Veraltete Kommentare dürfen niemals stehen bleiben.
5. **Windows-ASCII-Sonderregel für `install.ps1`:** `install.ps1` muss zwingend **100 % reines ASCII ohne UTF-8-BOM** bleiben (in deutschen Kommentaren `ae`/`oe`/`ue`/`ss` verwenden, niemals rohe Umlaute, `ß` oder typografische Gedankenstriche), damit Windows PowerShell 5.1 niemals Zeichenfehler auslöst.
