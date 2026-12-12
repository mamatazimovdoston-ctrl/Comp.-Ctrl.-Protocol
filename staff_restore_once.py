"""Apply the explicitly requested single staff record during this deployment."""
import json
import os
from contextlib import closing

from staff_data import calculate, norm, validate


def restore_from_env(store):
    payload = os.getenv("STAFF_SINGLE_RESTORE_DEC12")
    if not payload:
        return
    record = json.loads(payload)
    validate(record, store.custom())
    assignment_fields = ("name", "birth", "region", "court", "specialty", "position", "rate")
    expected = tuple(norm(record.get(key)) for key in assignment_fields)
    with closing(store.connect()) as db, db:
        db.execute("BEGIN IMMEDIATE")
        existing = [json.loads(body) for (body,) in db.execute("SELECT body FROM records")]
        added = not any(tuple(norm(item.get(key)) for key in assignment_fields) == expected
                        for item in existing)
        if added:
            db.execute("INSERT INTO records(body) VALUES (?)", (json.dumps(record, ensure_ascii=False),))
    if added:
        existing.append(record)
    total = sum(count for _, count in calculate(existing, 0))
    print(f"Staff restoration completed: inserted={int(added)}, report_staff={total}.", flush=True)
