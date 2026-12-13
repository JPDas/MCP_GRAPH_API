import os
import secrets
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import urlencode, urlsplit, urlunsplit

import msal
import requests
import uvicorn
from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException, Request
from pydantic import BaseModel, Field
from fastapi.responses import JSONResponse, RedirectResponse


load_dotenv(dotenv_path=Path(__file__).with_name(".env"))

__version__ = "0.9.0"
_SESSION_COOKIE = "graph_api_session"
_SESSION_MAX_AGE = 8 * 60 * 60


@dataclass
class PendingAuthorization:
    flow: dict[str, Any]
    token_cache: msal.SerializableTokenCache


@dataclass
class UserSession:
    user: dict[str, Any]
    token_cache: msal.SerializableTokenCache


class SendMailRequest(BaseModel):
    to: str = Field(min_length=3)
    subject: str = Field(min_length=1, max_length=255)
    body: str


_pending_authorizations: dict[str, PendingAuthorization] = {}
_user_sessions: dict[str, UserSession] = {}

app = FastAPI(title="Graph API")


def _required_setting(name: str) -> str:
    value = os.getenv(name)
    if not value:
        raise HTTPException(
            status_code=500,
            detail=f"Missing required environment variable: {name}",
        )
    return value


def _scopes() -> list[str]:
    return os.getenv("SCOPE", "").split()


def _create_msal_app(
    token_cache: msal.SerializableTokenCache,
) -> msal.ConfidentialClientApplication:
    return msal.ConfidentialClientApplication(
        client_id=_required_setting("CLIENT_ID"),
        client_credential=_required_setting("CLIENT_SECRET"),
        authority=_required_setting("AUTHORITY"),
        token_cache=token_cache,
    )


def _configured_app_root() -> str:
    redirect_uri = _required_setting("REDIRECT_URI")
    parsed_uri = urlsplit(redirect_uri)
    if not parsed_uri.scheme or not parsed_uri.netloc:
        raise HTTPException(
            status_code=500,
            detail="REDIRECT_URI must be an absolute URL.",
        )
    return urlunsplit((parsed_uri.scheme, parsed_uri.netloc, "/", "", ""))


def _session_for_request(request: Request) -> tuple[str | None, UserSession | None]:
    session_id = request.cookies.get(_SESSION_COOKIE)
    if not session_id:
        return None, None
    return session_id, _user_sessions.get(session_id)


@app.get("/health")
def health_check() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/login")
def login(request: Request) -> RedirectResponse:
    old_session_id = request.cookies.get(_SESSION_COOKIE)
    if old_session_id:
        _pending_authorizations.pop(old_session_id, None)
        _user_sessions.pop(old_session_id, None)

    session_id = secrets.token_urlsafe(32)
    token_cache = msal.SerializableTokenCache()
    flow = _create_msal_app(token_cache).initiate_auth_code_flow(
        scopes=_scopes(),
        redirect_uri=_required_setting("REDIRECT_URI"),
    )
    authorization_url = flow.get("auth_uri")
    if not authorization_url:
        raise HTTPException(
            status_code=500,
            detail=flow.get("error_description", "Could not start sign-in."),
        )

    _pending_authorizations[session_id] = PendingAuthorization(
        flow=flow,
        token_cache=token_cache,
    )
    response = RedirectResponse(authorization_url)
    response.set_cookie(
        key=_SESSION_COOKIE,
        value=session_id,
        max_age=_SESSION_MAX_AGE,
        httponly=True,
        secure=request.url.scheme == "https",
        samesite="lax",
        path="/",
    )
    return response


@app.get("/getAToken")
def get_access_token(request: Request) -> RedirectResponse:
    session_id = request.cookies.get(_SESSION_COOKIE)
    pending = _pending_authorizations.pop(session_id, None) if session_id else None
    if not session_id or pending is None:
        raise HTTPException(
            status_code=400,
            detail="No sign-in flow was found. Start again at /login.",
        )

    try:
        result = _create_msal_app(pending.token_cache).acquire_token_by_auth_code_flow(
            pending.flow,
            dict(request.query_params),
        )
    except ValueError as exc:
        raise HTTPException(
            status_code=400,
            detail="The sign-in response could not be validated.",
        ) from exc

    if result.get("error"):
        raise HTTPException(
            status_code=401,
            detail=result.get("error_description", "Microsoft sign-in failed."),
        )

    user = result.get("id_token_claims")
    if not isinstance(user, dict):
        raise HTTPException(
            status_code=401,
            detail="Microsoft sign-in did not return user claims.",
        )

    _user_sessions[session_id] = UserSession(
        user=user,
        token_cache=pending.token_cache,
    )
    return RedirectResponse("/", status_code=303)


@app.get("/", response_model=None)
def index(request: Request) -> dict[str, Any] | RedirectResponse:
    _, session = _session_for_request(request)
    if session is None:
        return RedirectResponse("/login")

    return {
        "user": session.user,
        "api_endpoint": os.getenv("ENDPOINT"),
        "title": f"FastAPI Web App Sample v{__version__}",
    }


@app.get("/call_api", response_model=None)
def call_downstream_api(request: Request) -> dict[str, Any] | RedirectResponse:
    session_id, session = _session_for_request(request)
    if session is None or session_id is None:
        return RedirectResponse("/login")

    scopes = _scopes()
    if not scopes:
        return {
            "result": "Did you forget to set the SCOPE environment variable?"
        }

    msal_app = _create_msal_app(session.token_cache)
    accounts = msal_app.get_accounts()
    token_result = (
        msal_app.acquire_token_silent(scopes, account=accounts[0])
        if accounts
        else None
    )
    access_token = token_result.get("access_token") if token_result else None
    if not access_token:
        raise HTTPException(
            status_code=401,
            detail="No access token is available. Sign in again at /login.",
        )

    endpoint = os.getenv("ENDPOINT")
    if not endpoint:
        raise HTTPException(
            status_code=500,
            detail="Missing required environment variable: ENDPOINT",
        )

    try:
        response = requests.get(
            endpoint,
            headers={"Authorization": f"Bearer {access_token}"},
            timeout=30,
        )
        response.raise_for_status()
        result = response.json()
    except ValueError as exc:
        raise HTTPException(
            status_code=502,
            detail="The downstream API returned invalid JSON.",
        ) from exc
    except requests.RequestException as exc:
        raise HTTPException(
            status_code=502,
            detail="The downstream API request failed.",
        ) from exc

    return {"result": result}


@app.post("/send_mail", response_model=None)
def send_mail(
    payload: SendMailRequest,
    request: Request,
) -> JSONResponse:
    session_id, session = _session_for_request(request)
    if session is None or session_id is None:
        raise HTTPException(
            status_code=401,
            detail="Sign in at /login before sending mail.",
        )

    scopes = _scopes()
    if not scopes:
        raise HTTPException(
            status_code=500,
            detail="Missing required environment variable: SCOPE",
        )

    msal_app = _create_msal_app(session.token_cache)
    accounts = msal_app.get_accounts()
    token_result = (
        msal_app.acquire_token_silent(scopes, account=accounts[0])
        if accounts
        else None
    )
    access_token = token_result.get("access_token") if token_result else None
    if not access_token:
        detail = (
            token_result.get("error_description")
            if token_result
            else "No signed-in account was found."
        )
        raise HTTPException(
            status_code=401,
            detail=(
                f"{detail} Sign out and sign in again to grant the Mail.Send "
                "permission."
            ),
        )

    message = {
        "message": {
            "subject": payload.subject,
            "body": {
                "contentType": "Text",
                "content": payload.body,
            },
            "toRecipients": [
                {"emailAddress": {"address": payload.to}},
            ],
        },
        "saveToSentItems": True,
    }

    try:
        response = requests.post(
            "https://graph.microsoft.com/v1.0/me/sendMail",
            headers={"Authorization": f"Bearer {access_token}"},
            json=message,
            timeout=30,
        )
        response.raise_for_status()
    except requests.RequestException as exc:
        detail = "Microsoft Graph sendMail request failed."
        if isinstance(exc, requests.HTTPError) and exc.response is not None:
            try:
                error = exc.response.json().get("error", {})
            except ValueError:
                error = {}
            if isinstance(error, dict) and error.get("message"):
                detail = error["message"]
        raise HTTPException(status_code=502, detail=detail) from exc

    return JSONResponse(
        status_code=202,
        content={
            "status": "accepted",
            "message": "Microsoft Graph accepted the request; delivery is not confirmed.",
        },
    )


@app.get("/logout")
def logout(request: Request) -> RedirectResponse:
    session_id = request.cookies.get(_SESSION_COOKIE)
    if session_id:
        _pending_authorizations.pop(session_id, None)
        _user_sessions.pop(session_id, None)

    logout_redirect_uri = os.getenv("POST_LOGOUT_REDIRECT_URI") or _configured_app_root()
    authority = _required_setting("AUTHORITY").rstrip("/")
    logout_url = (
        f"{authority}/oauth2/v2.0/logout?"
        f"{urlencode({'post_logout_redirect_uri': logout_redirect_uri})}"
    )
    response = RedirectResponse(logout_url)
    response.delete_cookie(key=_SESSION_COOKIE, path="/")
    return response


if __name__ == "__main__":
    uvicorn.run(
        app,
        host="127.0.0.1",
        port=9090,
    )
