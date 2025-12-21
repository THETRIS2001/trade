from __future__ import annotations

import asyncio
import json
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from fastapi import FastAPI, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse

from . import estratto_to_xlsx


@dataclass
class Job:
    id: str
    status: str = "running"
    logs: list[str] = field(default_factory=list)
    done: asyncio.Event = field(default_factory=asyncio.Event)
    output_path: Path | None = None
    error: str | None = None


jobs: dict[str, Job] = {}
tmp_dir = Path(__file__).resolve().parent / "tmp"
tmp_dir.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="Trade PDF → Excel")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)


def _append(job: Job, msg: str):
    job.logs.append(msg)


class _LogWriter:
    def __init__(self, job: Job):
        self.job = job

    def write(self, s: str):
        if not s:
            return
        for line in s.splitlines():
            if line.strip():
                _append(self.job, line.rstrip())

    def flush(self):
        return


async def _run_job(job: Job, pdf_path: Path, xlsx_path: Path):
    import sys
    from contextlib import redirect_stdout, redirect_stderr

    try:
        _append(job, "Inizio conversione PDF → Excel (backend Python)")
        writer = _LogWriter(job)

        def _do_convert():
            with redirect_stdout(writer), redirect_stderr(writer):
                estratto_to_xlsx.main(str(pdf_path), str(xlsx_path))

        await asyncio.to_thread(_do_convert)
        job.output_path = xlsx_path
        job.status = "done"
        _append(job, "Conversione completata.")
    except Exception as exc:
        job.status = "error"
        job.error = str(exc)
        _append(job, f"Errore: {exc}")
    finally:
        job.done.set()


@app.post("/api/convert/start")
async def start(pdf_file: UploadFile = File(...)) -> JSONResponse:
    job_id = uuid.uuid4().hex
    job = Job(id=job_id)
    jobs[job_id] = job

    pdf_path = tmp_dir / f"{job_id}_{pdf_file.filename}"
    xlsx_path = tmp_dir / f"{job_id}_estratto_conto.xlsx"

    content = await pdf_file.read()
    pdf_path.write_bytes(content)

    asyncio.create_task(_run_job(job, pdf_path, xlsx_path))
    return JSONResponse({"job_id": job_id})


@app.get("/api/convert/logs/{job_id}")
async def logs(job_id: str) -> StreamingResponse:
    job = jobs.get(job_id)
    if not job:
        return StreamingResponse(iter(()), media_type="text/event-stream", status_code=404)

    async def gen():
        last = 0
        while True:
            while last < len(job.logs):
                msg = job.logs[last]
                last += 1
                yield f"data: {json.dumps({'message': msg})}\n\n"
            if job.done.is_set():
                payload: dict[str, Any] = {"status": job.status}
                if job.status == "done":
                    payload["result_url"] = f"/api/convert/result/{job_id}"
                if job.status == "error":
                    payload["error"] = job.error or "Errore sconosciuto"
                yield f"event: done\ndata: {json.dumps(payload)}\n\n"
                break
            await asyncio.sleep(0.25)

    return StreamingResponse(gen(), media_type="text/event-stream")


@app.get("/api/convert/result/{job_id}")
async def result(job_id: str):
    job = jobs.get(job_id)
    if not job or job.status != "done" or not job.output_path or not job.output_path.exists():
        return JSONResponse({"error": "not_ready"}, status_code=404)
    return FileResponse(
        job.output_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="estratto_conto.xlsx",
    )

