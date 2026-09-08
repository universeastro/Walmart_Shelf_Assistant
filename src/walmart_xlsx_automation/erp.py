from __future__ import annotations

import json
import re
from pathlib import Path

from walmart_xlsx_automation.models import ScanFinding


class ErpSensitiveScanner:
    """Upload one scan file and capture the ERP result after explicit CLI invocation."""

    def __init__(self, url: str, selectors: dict[str, str]):
        self.url = url
        self.selectors = selectors

    def scan(
        self,
        file_path: str | Path,
        output_dir: str | Path,
        *,
        profile_dir: str | Path,
        headed: bool = True,
    ) -> list[ScanFinding]:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as exc:
            raise RuntimeError("Install the 'erp' optional dependency and Playwright Chromium") from exc

        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)
        with sync_playwright() as playwright:
            context = playwright.chromium.launch_persistent_context(
                str(Path(profile_dir)), headless=not headed
            )
            try:
                page = context.pages[0] if context.pages else context.new_page()
                page.goto(self.url, wait_until="domcontentloaded")
                if "login" in page.url.lower():
                    raise RuntimeError(
                        "ERP login is required. Log in manually in the persistent profile, then rerun."
                    )
                page.get_by_text(self.selectors["scan_button_text"], exact=True).click()
                page.locator(self.selectors.get("file_input", "input[type=file]")).last.set_input_files(
                    str(Path(file_path).resolve())
                )
                confirm_text = self.selectors.get("confirm_button_text", "")
                if confirm_text:
                    confirm = page.get_by_text(confirm_text, exact=True)
                    if confirm.is_visible():
                        confirm.click()
                row_selector = self.selectors.get("result_rows", "table tbody tr")
                page.wait_for_selector(row_selector, timeout=120_000)
                page.screenshot(path=str(output_dir / "scan_result.png"), full_page=True)
                texts = page.locator(row_selector).all_inner_texts()
                (output_dir / "raw_result.json").write_text(
                    json.dumps(texts, ensure_ascii=False, indent=2), encoding="utf-8"
                )
                return self._parse_rows(texts)
            finally:
                context.close()

    @staticmethod
    def _parse_rows(rows: list[str]) -> list[ScanFinding]:
        findings: list[ScanFinding] = []
        pattern = re.compile(r"(?:风险评估|风险等级)\s*[:：]?\s*([A-Za-z])")
        for row in rows:
            match = pattern.search(row)
            if match:
                cells = [part.strip() for part in re.split(r"\t|\s{2,}", row) if part.strip()]
                findings.append(ScanFinding(
                    sku="", field="", term=cells[0] if cells else "",
                    risk_level=match.group(1).upper(), original_text=row,
                ))
        return findings

