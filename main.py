from datetime import datetime, timezone
from fastapi import FastAPI, Request
from fastapi.responses import PlainTextResponse
from pydantic import BaseModel

app = FastAPI(
    title="Jayaprakash FastAPI Application",
    description="Welcome API with GET and POST endpoints",
    version="1.0.0"
)

DEFAULT_NAME = "Jayaprakash.J"


class User(BaseModel):
    name: str | None = None


def generate_welcome(name: str, request: Request):
    timestamp = datetime.now(timezone.utc).astimezone().isoformat(
        timespec="seconds"
    )

    server = request.scope.get("server")
    port = server[1] if server else "Unknown"

    return (
        f"Welcome!!! {name}\n"
        f"{name}'s Login Time: {timestamp}\n"
        f"Port logged in: {port}"
    )


# GET: Default endpoint
@app.get("/", response_class=PlainTextResponse)
def read_root(request: Request):
    return generate_welcome(DEFAULT_NAME, request)


# GET: Dynamic username
@app.get("/welcome", response_class=PlainTextResponse)
def welcome_get(request: Request, name: str = DEFAULT_NAME):
    return generate_welcome(name or DEFAULT_NAME, request)


# POST: Username from JSON body
@app.post("/welcome", response_class=PlainTextResponse)
def welcome_post(request: Request, user: User | None = None):
    name = user.name if user and user.name else DEFAULT_NAME
    return generate_welcome(name, request)