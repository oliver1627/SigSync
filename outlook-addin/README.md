# SigSync Outlook add-in

This add-in inserts the assigned signature automatically when a user starts a new Outlook message.

## Build

```sh
npm install
npm run build
```

Host `function.html`, `dist/index.js`, and `manifest.xml` on the same HTTPS domain as the SigSync API, then deploy `manifest.xml` from Microsoft 365 admin center > Settings > Integrated apps.
