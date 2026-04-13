import asyncio
import os
from collections import defaultdict
from contextlib import asynccontextmanager
from datetime import datetime

import uvicorn
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

import main

WEB_DIR = main.BASE_DIR / "web"
STARTUP_ERROR: str | None = None
DEFAULT_WEB_HOST = os.getenv("WEB_HOST", "127.0.0.1")
DEFAULT_WEB_PORT = int(os.getenv("WEB_PORT", "8000"))


class RecommendationRequest(BaseModel):
    school: str
    dept: str
    direction: str
    student_profile: str


def build_school_tree(items: list[dict[str, str]]) -> dict[str, list[str]]:
    school_tree: dict[str, list[str]] = defaultdict(list)
    for item in items:
        school_tree[item["school"]].append(item["dept"])

    return {
        school: sorted(depts)
        for school, depts in sorted(school_tree.items(), key=lambda pair: pair[0])
    }


def ensure_runtime_ready() -> None:
    if STARTUP_ERROR:
        raise RuntimeError(STARTUP_ERROR)
    main.ensure_school_config_loaded()


@asynccontextmanager
async def lifespan(_: FastAPI):
    global STARTUP_ERROR

    try:
        main.ensure_school_config_loaded()
    except Exception as exc:
        STARTUP_ERROR = f"读取 schools.xlsx 失败：{exc}"

    yield


app = FastAPI(
    title="导师推荐助手 Web",
    lifespan=lifespan,
)
app.mount("/static", StaticFiles(directory=WEB_DIR), name="static")


@app.get("/")
async def index():
    return FileResponse(WEB_DIR / "index.html")


@app.get("/healthz")
async def healthz():
    return {
        "ok": True,
        "startup_error": STARTUP_ERROR or "",
        "time": datetime.now().isoformat(timespec="seconds"),
    }


@app.get("/api/options")
async def get_options():
    if STARTUP_ERROR:
        return {
            "ready": False,
            "error": STARTUP_ERROR,
            "items": [],
            "schools": {},
            "total": 0,
        }

    items = main.get_supported_school_departments()
    return {
        "ready": True,
        "error": "",
        "items": items,
        "schools": build_school_tree(items),
        "total": len(items),
    }


@app.post("/api/recommend")
async def recommend(payload: RecommendationRequest):
    try:
        ensure_runtime_ready()
        started_at = datetime.now()
        result = await asyncio.to_thread(
            main.run_recommendation,
            payload.school,
            payload.dept,
            payload.direction,
            payload.student_profile,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"生成推荐失败：{exc}") from exc

    duration_seconds = round((datetime.now() - started_at).total_seconds(), 2)
    return {
        "result": result,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "duration_seconds": duration_seconds,
    }


if __name__ == "__main__":
    uvicorn.run(
        "web_app:app",
        host=DEFAULT_WEB_HOST,
        port=DEFAULT_WEB_PORT,
        reload=False,
    )
