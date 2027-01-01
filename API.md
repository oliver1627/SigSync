# SigSync API

The API runs from the same Railway service as the SigSync web app.

## Endpoints

| Method | Endpoint | Purpose |
| --- | --- | --- |
| `GET` | `/api/health` | Check service health |
| `GET` | `/api/signatures` | List assigned signatures |
| `GET` | `/api/signatures/{email}` | Get one user signature |
| `POST` | `/api/signatures` | Create or replace a user signature |
| `DELETE` | `/api/signatures/{email}` | Remove a user signature |

### Create or replace a signature

```json
{
  "email": "user@example.com",
  "signatureHtml": "<table>...</table>",
  "profile": {
    "fullName": "Example User",
    "title": "Program Lead"
  }
}
```

Example:

```sh
curl -X POST https://sigsync-production-b3650bc3.up.railway.app/api/signatures \
  -H "Content-Type: application/json" \
  -d '{"email":"user@example.com","signatureHtml":"<b>Example User</b>"}'
```

The Outlook add-in calls `GET /api/signatures/{email}` when a new message is composed.

## Storage

Signatures are persisted to `data/signatures.json`. Set `SIGSYNC_SIGNATURES_FILE` in Railway if a persistent volume or database-backed path is preferred. For production, add authentication and move the store to a managed database.
