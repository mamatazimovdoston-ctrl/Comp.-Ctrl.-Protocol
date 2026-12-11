"""Prepare the mounted staff directory before running the bot as an unprivileged user."""
import errno
import os
from pathlib import Path
import sys

BOT_UID = 10001
BOT_GID = 10001

if os.geteuid() == 0:
    mount = os.getenv("RAILWAY_VOLUME_MOUNT_PATH")
    if mount and Path(mount).is_mount() and not os.getenv("STAFF_DB_PATH"):
        directory = Path(mount) / "staff"
        try:
            directory.mkdir(mode=0o700, exist_ok=True)
            os.chown(directory, BOT_UID, BOT_GID)
            os.chmod(directory, 0o700)
        except OSError as exc:
            print(f"Xodimlar diskini tayyorlab bo‘lmadi: {errno.errorcode.get(exc.errno, 'IO')}",
                  file=sys.stderr, flush=True)
        else:
            os.environ["STAFF_DB_PATH"] = str(directory / "staff.sqlite3")
    os.setgroups([])
    os.setgid(BOT_GID)
    os.setuid(BOT_UID)

os.execv(sys.executable, [sys.executable, str(Path(__file__).with_name("bot.py"))])
