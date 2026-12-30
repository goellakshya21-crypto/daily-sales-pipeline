"""Try the whole flow with invented reports. No mailbox or password needed.

    python demo.py

Makes two weeks of reports, puts them in daily_received/ and runs the folder step.
"""
import shutil

import config
import main
import make_sample_reports

if __name__ == "__main__":
    main.start_log()
    config.RECEIVED_DIR.mkdir(parents=True, exist_ok=True)
    for report in make_sample_reports.make_all():
        shutil.copyfile(report, config.RECEIVED_DIR / report.name)
    main.run(with_email=False)
    print(f"\nDone. Open {config.VIEW_FILE.relative_to(config.HOME)}, or the dashboard in dashboard/SalesDashboard.pbip.")
