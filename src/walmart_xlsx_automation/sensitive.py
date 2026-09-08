from __future__ import annotations

import json
from dataclasses import asdict
from pathlib import Path

from walmart_xlsx_automation.models import ScanFinding, WorkflowState


class SensitiveScanGate:
    def __init__(self, risk_order: dict[str, int], threshold: str, max_rounds: int = 3):
        if threshold not in risk_order:
            raise ValueError(f"Unknown risk threshold: {threshold}")
        self.risk_order = risk_order
        self.threshold = threshold
        self.max_rounds = max_rounds
        self.state = WorkflowState.CONTENT_READY
        self.round_number = 0
        self.findings: list[ScanFinding] = []

    def scan_file_created(self) -> None:
        if self.state not in {WorkflowState.CONTENT_READY, WorkflowState.REWRITING}:
            raise ValueError(f"Cannot create scan file from {self.state}")
        self.state = WorkflowState.SCAN_FILE_CREATED

    def scan_started(self, round_number: int | None = None) -> None:
        if self.state != WorkflowState.SCAN_FILE_CREATED:
            raise ValueError(f"Cannot start scan from {self.state}")
        next_round = self.round_number + 1 if round_number is None else round_number
        if next_round < 1:
            raise ValueError("Scan round must be at least 1")
        self.round_number = next_round
        self.state = WorkflowState.SCANNING

    def apply_result(self, findings: list[ScanFinding]) -> WorkflowState:
        if self.state != WorkflowState.SCANNING:
            raise ValueError(f"Cannot apply scan result from {self.state}")
        for finding in findings:
            finding.round_number = self.round_number
        self.findings.extend(findings)
        threshold_value = self.risk_order[self.threshold]
        blocking = [
            finding for finding in findings
            if self.risk_order.get(finding.risk_level, threshold_value + 1) > threshold_value
        ]
        if not blocking:
            self.state = WorkflowState.APPROVED
        elif self.round_number >= self.max_rounds:
            self.state = WorkflowState.MANUAL_REVIEW
        else:
            self.state = WorkflowState.BLOCKED
        return self.state

    def begin_rewrite(self) -> None:
        if self.state != WorkflowState.BLOCKED:
            raise ValueError(f"Cannot rewrite from {self.state}")
        self.state = WorkflowState.REWRITING

    def save(self, path: str | Path) -> None:
        payload = {
            "state": self.state.value,
            "round_number": self.round_number,
            "threshold": self.threshold,
            "findings": [asdict(item) for item in self.findings],
        }
        Path(path).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def load_findings(path: str | Path) -> list[ScanFinding]:
    findings, _, _ = load_scan_result(path)
    return findings


def load_scan_result(path: str | Path) -> tuple[list[ScanFinding], int, dict]:
    raw = json.loads(Path(path).read_text(encoding="utf-8"))
    items = raw.get("findings", raw) if isinstance(raw, dict) else raw
    findings = [ScanFinding(**item) for item in items]
    explicit_round = raw.get("round_number") if isinstance(raw, dict) else None
    finding_rounds = [item.round_number for item in findings if item.round_number]
    round_number = int(explicit_round or (max(finding_rounds) if finding_rounds else 1))
    if round_number < 1:
        raise ValueError("Scan result round_number must be at least 1")
    return findings, round_number, raw if isinstance(raw, dict) else {"findings": raw}
