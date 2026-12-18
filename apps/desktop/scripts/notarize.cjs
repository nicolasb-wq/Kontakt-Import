const path = require('node:path');

exports.default = async function notarizeApp(context) {
  const { electronPlatformName, appOutDir } = context;
  if (electronPlatformName !== 'darwin') {
    return;
  }

  const appleId = process.env.APPLE_ID;
  const appleIdPassword = process.env.APPLE_APP_SPECIFIC_PASSWORD;
  const teamId = process.env.APPLE_TEAM_ID;

  if (!appleId || !appleIdPassword || !teamId) {
    console.log(
      '[notarize] Übersprungen: APPLE_ID / APPLE_APP_SPECIFIC_PASSWORD / APPLE_TEAM_ID sind nicht gesetzt.',
    );
    return;
  }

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
    console.warn('[notarize] Hinweis:', err instanceof Error ? err.message : err);
  }
};
