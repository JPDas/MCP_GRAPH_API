# Graph API

Run the API locally:

```powershell
python main.py
```

Uvicorn serves HTTP directly at `http://localhost:9090`.

Authentication uses the Microsoft identity settings in `.env`. Register the
exact `REDIRECT_URI` (`http://localhost:9090/getAToken`) in the Microsoft app
registration. This configuration uses the `/consumers/` authority and is for
personal Microsoft accounts. `CLIENT_SECRET` is only for Microsoft
authentication.

The `/call_api` endpoint calls Microsoft Graph at the configured `ENDPOINT`.
For the default `/me/messages` endpoint, add the delegated `Mail.Read`
permission to the app registration and grant consent. The configured scopes
include `User.Read`, `Mail.Read`, and `Mail.Send`.

- `/` signs the user in and returns the signed-in user's claims as JSON.
- `/call_api` calls the configured downstream API using the user's access token.
- `POST /send_mail` sends a text email through Microsoft Graph. Add the
  delegated `Mail.Send` permission to the app registration and grant consent.
  After changing permissions, sign out and back in to consent to the new scope.
  A `202 Accepted` response means Graph accepted the send request; it does not
  confirm delivery to the recipient.
  Send JSON with `to`, `subject`, and `body`, for example:

```json
{
  "to": "recipient@example.com",
  "subject": "Hello",
  "body": "This message was sent using Microsoft Graph."
}
```

- `/logout` signs out and clears the local session.
- `/health` is an unauthenticated health check at
  <http://localhost:9090/health>. It returns:

```json
{"status":"ok"}
```

User sessions and token caches are held in memory; restarting the process clears
them, and multi-worker deployments need shared session and cache storage.