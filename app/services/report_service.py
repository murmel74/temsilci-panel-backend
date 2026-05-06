# app/services/report_service.py
from typing import Callable, Optional, Dict, Any

from app.core.core_temsilci_akilli import run_full_report, run_dashboard_only


class ReportService:
    def __init__(self, log_callback: Optional[Callable[[str], None]] = None):
        self.log_callback = log_callback

    def run_full(
        self,
        input_file: str,
        klasman_file: str,
        output_dir: str,
        apply_dashboard: bool = True,
    ) -> Dict[str, Any]:
        return run_full_report(
            input_xlsx=input_file,
            klasman_map_file=klasman_file,
            output_dir=output_dir,
            log_callback=self.log_callback,
            apply_dashboard=apply_dashboard,
        )

    def run_dashboard_only(
        self,
        input_file: str,
        save_as_new_file: bool = False,
    ) -> Dict[str, Any]:
        return run_dashboard_only(
            input_excel=input_file,
            log_callback=self.log_callback,
            save_as_new_file=save_as_new_file,
        )