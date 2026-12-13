import os
import secrets
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any, AsyncGenerator
from urllib.parse import urlsplit

import msal
import requests
import uvicorn
from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import JSONResponse, RedirectResponse
from mcp.server.fastmcp import FastMCP


ROOT_DIR = Path(__file__).resolve().parent.parent
load_dotenv(ROOT_DIR / ".env")

_SESSION_COOKIE = "graph_mcp_login"
_SESSION_MAX_AGE = 8 * 60 * 60
_GRAPH_SEND_MAIL_URL = "https://graph.microsoft.com/v1.0/me/sendMail"
_token_cache = msal.SerializableTokenCache()
_pending_authorizations: dict[str, dict[str, Any]] = {}

mcp = FastMCP("Microsoft Graph Mail")


def _required_setting(name: str) -> str:
    value = os.getenv(name)
    if not value:
        raise HTTPException(
            status_code=500,
            detail=f"Missing required environment variable: {name}",
        )
    return value


def _scopes() -> list[str]:
    scopes = os.getenv("SCOPE", "").split()
    if not any(scope.casefold().endswith("mail.send") for scope in scopes):
        scopes.append("Mail.Send")
    return scopes


def _redirect_uri() -> str:
    redirect_uri = os.getenv("MCP_REDIRECT_URI") or _required_setting("REDIRECT_URI")
    parsed_uri = urlsplit(redirect_uri)
    if (
        not parsed_uri.scheme
        or not parsed_uri.netloc
        or parsed_uri.path.rstrip("/") != "/getAToken"
    ):
        raise HTTPException(
            status_code=500,
            detail=(
                "MCP_REDIRECT_URI or REDIRECT_URI must be an absolute URL "
                "ending in /getAToken."
            ),
        )
    return redirect_uri


def _create_msal_app() -> msal.ConfidentialClientApplication:
    return msal.ConfidentialClientApplication(
        client_id=_required_setting("CLIENT_ID"),
        client_credential=_required_setting("CLIENT_SECRET"),
        authority=_required_setting("AUTHORITY"),
        token_cache=_token_cache,
    )


def _access_token() -> str:
    msal_app = _create_msal_app()
    accounts = msal_app.get_accounts()
    token_result = (
        msal_app.acquire_token_silent(_scopes(), account=accounts[0])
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
        raise RuntimeError(
            f"{detail} Sign in at /login and grant the Microsoft Graph "
            "Mail.Send delegated permission."
        )
    return access_token


@mcp.tool()
def send_email(to: str, subject: str, body: str) -> dict[str, str]:
    """Send a plain-text email through Microsoft Graph as the signed-in user."""
    if not to.strip():
        raise ValueError("The recipient address must not be empty.")
    if not subject.strip():
        raise ValueError("The subject must not be empty.")

    message = {
        "message": {
            "subject": subject,
            "body": {
                "contentType": "Text",
                "content": body,
            },
            "toRecipients": [
                {"emailAddress": {"address": to}},
            ],
        },
        "saveToSentItems": True,
    }

    try:
        response = requests.post(
            _GRAPH_SEND_MAIL_URL,
            headers={"Authorization": f"Bearer {_access_token()}"},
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
        raise RuntimeError(detail) from exc

    return {
        "status": "accepted",
        "message": "Microsoft Graph accepted the request; delivery is not confirmed.",
    }


@asynccontextmanager
async def lifespan(_: FastAPI) -> AsyncGenerator[None, None]:
    async with mcp.session_manager.run():
        yield


app = FastAPI(title="Microsoft Graph Mail MCP", lifespan=lifespan)


@app.get("/login")
def login(request: Request) -> RedirectResponse:
    session_id = secrets.token_urlsafe(32)
    flow = _create_msal_app().initiate_auth_code_flow(
        scopes=_scopes(),
        redirect_uri=_redirect_uri(),
    )
    authorization_url = flow.get("auth_uri")
    if not authorization_url:
        raise HTTPException(
            status_code=500,
            detail=flow.get("error_description", "Could not start sign-in."),
        )

    _pending_authorizations[session_id] = flow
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
def get_access_token(request: Request) -> JSONResponse:
    session_id = request.cookies.get(_SESSION_COOKIE)
    flow = _pending_authorizations.pop(session_id, None) if session_id else None
    if flow is None:
        raise HTTPException(
            status_code=400,
            detail="No sign-in flow was found. Start again at /login.",
        )

    try:
        result = _create_msal_app().acquire_token_by_auth_code_flow(
            flow,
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

    return JSONResponse(
        status_code=200,
        content={
            "status": "signed_in",
            "message": "Sign-in succeeded. Return to your MCP client to send email.",
        },
    )


app.mount("/", mcp.streamable_http_app())


if __name__ == "__main__":
    uvicorn.run(
        "server:app",
        host="127.0.0.1",
        port=int(os.getenv("MCP_PORT", "9090")),
        app_dir=str(Path(__file__).resolve().parent),
    )
