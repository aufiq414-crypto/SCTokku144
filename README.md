# SCTokku144
pencatatan gudang untuk stock keluar masuk dan memuat laporan yang presisi dan tepat

## Security setup (required after security update)

1. Open the bound Google Apps Script project.
2. In the editor, select and run `initializeSecurityCredentials_` once.
3. Approve the requested permissions. Open **Execution log** and securely save the newly generated Admin password. The password is not printed again after initialization.
4. Deploy a **new version** of the web app so the updated server code is active. Keep the existing deployment URL.
5. Sign in with username `ctgudang` and the generated password. Admin write operations now require a signed, expiring server-verified session.
6. Do not share the execution log or commit Script Properties values. If the password is lost, reset the three `SCTOKKU_*` Script Properties from the Apps Script project settings and run the initializer again.

The visitor experience and page markup/layout are unchanged. Visitor-mode data reading remains available because the app currently supports anonymous visitor access; restrict the web-app deployment audience if inventory data must not be publicly readable.
