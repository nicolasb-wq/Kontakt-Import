/**
 * @file notarize.cjs
 * @description `afterSign`-Hook für `electron-builder` zur Apple-Notarisierung der macOS-Desktop-App.
 *
 * Architektur und Zusammenspiel:
 * - Eingebunden in `apps/desktop/electron-builder.json5` unter `mac.afterSign`.
 * - Läuft automatisch im Anschluss an das Code-Signing eines macOS-Builds (`npm run package:mac`).
 * - Sendet `Kontakt-Import.app` über `@electron/notarize` an Apple, damit macOS Gatekeeper die App
 *   beim Endanwender ohne Warnmeldung zulässt.
 */

const path = require('node:path');

/**
 * Notarisiert das frisch gebaute macOS-App-Bundle, sofern der Build auf macOS läuft und alle
 * erforderlichen Apple-Developer-Zugangsdaten über Umgebungsvariablen hinterlegt sind.
 *
 * @param {import('electron-builder').AfterPackContext} context Build-Kontext von `electron-builder`.
 * @returns {Promise<void>}
 */
exports.default = async function notarizeApp(context) {
  const { electronPlatformName, appOutDir } = context;
  // Notarisierung ist ausschließlich für macOS (`darwin`) vorgesehen; Windows/Linux direkt überspringen
  if (electronPlatformName !== 'darwin') {
    return;
  }

  const appleId = process.env.APPLE_ID;
  const appleIdPassword = process.env.APPLE_APP_SPECIFIC_PASSWORD;
  const teamId = process.env.APPLE_TEAM_ID;

  // Lokale Test-Builds oder CI-Läufe ohne Apple-Secrets überspringen den Schritt sauber statt abzubrechen
  if (!appleId || !appleIdPassword || !teamId) {
    console.log(
      '[notarize] Übersprungen: APPLE_ID / APPLE_APP_SPECIFIC_PASSWORD / APPLE_TEAM_ID sind nicht gesetzt.',
    );
    return;
  }

  // Dynamischer ESM-Import von `@electron/notarize` innerhalb dieses CommonJS-Hooks samt Fehlertoleranz
  try {
    const { notarize } = await import('@electron/notarize');
    const appName = context.packager.appInfo.productFilename;
    await notarize({
      appPath: path.join(appOutDir, `${appName}.app`),
      appleId,
      appleIdPassword,
      teamId,
    });
    console.log(`[notarize] ${appName}.app erfolgreich notarisiert.`);
  } catch (err) {
    // Fehler lediglich als Hinweis ausgeben, damit lokale/unsignierte Paketierungen nicht hart scheitern
    console.warn('[notarize] Hinweis:', err instanceof Error ? err.message : err);
  }
};
