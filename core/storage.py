"""Job folders and cleanup."""

import os
import shutil
import time
import uuid

from config import OUTPUT_DIR, UPLOAD_DIR

def new_job_id():
    return time.strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6]

def new_job_dir(job_id):
    path = os.path.join(OUTPUT_DIR, job_id)
    os.makedirs(path, exist_ok=True)
    return path

def cleanup_old(keep_days=14):
    """Delete uploads and output jobs older than keep_days."""
    cutoff = time.time() - keep_days * 86400

    for root in (OUTPUT_DIR, UPLOAD_DIR):
        if not os.path.isdir(root):
            continue
        for name in os.listdir(root):
            path = os.path.join(root, name)
            try:
                if os.path.getmtime(path) < cutoff:
                    if os.path.isdir(path):
                        shutil.rmtree(path, ignore_errors=True)
                    else:
                        os.remove(path)
            except OSError:
                continue

def delete_job(job_id):
    path = os.path.join(OUTPUT_DIR, job_id)
    if os.path.isdir(path):
        shutil.rmtree(path, ignore_errors=True)

def is_inside_output(path):
    target = os.path.realpath(path)
    root = os.path.realpath(OUTPUT_DIR)
    return target == root or target.startswith(root + os.sep)
