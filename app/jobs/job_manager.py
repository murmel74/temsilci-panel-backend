import uuid
import threading
from datetime import datetime


JOBS = {}


def create_job():
    job_id = str(uuid.uuid4())

    JOBS[job_id] = {
        "job_id": job_id,
        "status": "created",
        "progress": 0,
        "message": "İş oluşturuldu",
        "created_at": datetime.now().isoformat(),
        "finished_at": None,
        "result": None,
        "error": None,
        "logs": []
    }

    return job_id


def add_log(job_id, message):
    if job_id in JOBS:
        JOBS[job_id]["logs"].append(str(message))
        JOBS[job_id]["message"] = str(message)


def update_job(job_id, status=None, progress=None, message=None, result=None, error=None):
    if job_id not in JOBS:
        return

    if status is not None:
        JOBS[job_id]["status"] = status

    if progress is not None:
        JOBS[job_id]["progress"] = progress

    if message is not None:
        JOBS[job_id]["message"] = message
        add_log(job_id, message)

    if result is not None:
        JOBS[job_id]["result"] = result

    if error is not None:
        JOBS[job_id]["error"] = error

    if status in ("completed", "failed"):
        JOBS[job_id]["finished_at"] = datetime.now().isoformat()


def get_job(job_id):
    return JOBS.get(job_id)


def run_in_thread(target, *args, **kwargs):
    thread = threading.Thread(
        target=target,
        args=args,
        kwargs=kwargs,
        daemon=True
    )
    thread.start()
    return thread