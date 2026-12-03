# Site Bills

Record site bills by photo or voice; room-wise monthly reports.

- App (GitHub Pages): https://sphomepvtltd-eng.github.io/sitebills/
- Backend: `apps-script/Code.gs` (Google Apps Script bound to the "Site Bills" Google Sheet)

## Update the backend

```
cd apps-script
clasp push --force
clasp update-deployment AKfycbxO9ZG4w9WrsOQpqdoC74c1KFlgaD6m1YdJyiuDW5L1symgYmjbujAdDDR1rxG9hX6g
```

Updating the same deployment keeps the `/exec` URL unchanged.

Script properties (Apps Script > Project Settings): `TEAM_PIN`, `ADMIN_PIN`, `ANTHROPIC_API_KEY`.
