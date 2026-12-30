"""Daily sales pipeline: email -> folder -> master workbook -> cleaned data for Power BI.

    python main.py                 check the email, then the folder
    python main.py --folder-only   check only the folder

A scheduler, such as Windows Task Scheduler, decides how often each one runs.
"""
import logging
import sys
import time
from contextlib import contextmanager

import clean_data
import config
import mailbox
import reports

log = logging.getLogger("pipeline")


def start_log():
    config.LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    screen = [logging.StreamHandler(sys.stdout)] if sys.stdout else []  # A scheduled run may have no window
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s",
                        handlers=[logging.FileHandler(config.LOG_FILE, encoding="utf-8"), *screen])


@contextmanager
def one_at_a_time():
    """Two runs never change the master at the same moment. The second one waits."""
    with open(config.LOCK_FILE, "w") as lock:
        if sys.platform == "win32":
            import msvcrt
            msvcrt.locking(lock.fileno(), msvcrt.LK_LOCK, 1)  # Waits up to 10 seconds
            try:
                yield
            finally:
                lock.seek(0)
                msvcrt.locking(lock.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            fcntl.flock(lock, fcntl.LOCK_EX)
            yield


def check(with_email=True):
    """One check. A problem in one step never stops the steps after it. Returns False if the email step failed."""
    email_ok = True
    if with_email:
        try:
            mailbox.save_reports_from_email()
        except Exception:
            email_ok = False
            log.exception("Email step failed. The folder is still checked.")
    reports.import_folder()
    try:
        if reports.copy_for_dashboard():
            log.info("Cleaned data updated: %s", clean_data.build())
    except Exception as error:
        log.warning("Dashboard data not updated, will try again: %s", error)
    return email_ok


def run(with_email=True):
    """Tries again after a failure, because a PC that has just been switched on may have no internet yet."""
    for attempt in range(1, config.MAX_TRIES + 1):
        try:
            with one_at_a_time():
                if check(with_email):
                    return True
        except Exception:
            log.exception("The check failed.")
        if attempt < config.MAX_TRIES:
            log.info("Trying again in %s seconds", config.RETRY_WAIT)
            time.sleep(config.RETRY_WAIT)
    return False


if __name__ == "__main__":
    start_log()
    sys.exit(0 if run("--folder-only" not in sys.argv) else 1)
