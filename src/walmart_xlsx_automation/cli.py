from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from dataclasses import asdict, replace
from pathlib import Path

from walmart_xlsx_automation.audit import AuditLog
from walmart_xlsx_automation.config import Settings, load_json
from walmart_xlsx_automation.content import (
    ContentLookup,
    OpenAIContentProvider,
    rewrite_findings,
)
from walmart_xlsx_automation.erp import ErpSensitiveScanner
from walmart_xlsx_automation.errors import WorkflowError
from walmart_xlsx_automation.fingerprints import sha256_file, workbook_fingerprint
from walmart_xlsx_automation.models import WorkflowState
from walmart_xlsx_automation.pricing import PriceLookup
from walmart_xlsx_automation.profiles import ProfileCatalog
from walmart_xlsx_automation.sensitive import load_scan_result
from walmart_xlsx_automation.template_registry import TemplateRegistry
from walmart_xlsx_automation.workflow import WalmartWorkflow


def _resolve_profile(
    args: argparse.Namespace,
    *,
    include_templates: bool,
) -> str | None:
    profile_id = getattr(args, "profile", None)
    if profile_id:
        conflicting = ["settings"]
        if include_templates:
            conflicting.extend(("registry", "template_dir"))
        supplied = [name for name in conflicting if getattr(args, name, None)]
        if supplied:
            flags = ", ".join(f"--{name.replace('_', '-')}" for name in supplied)
            raise ValueError(f"--profile cannot be combined with {flags}")
        profile = ProfileCatalog(args.profiles_file).validate(profile_id)
        args.settings = str(profile.settings_path)
        if include_templates:
            args.registry = str(profile.registry_path)
            args.template_dir = str(profile.template_dir)
        return profile.profile_id

    args.settings = getattr(args, "settings", None) or "config/default.json"
    if include_templates:
        args.registry = getattr(args, "registry", None) or "config/templates.json"
        args.template_dir = getattr(args, "template_dir", None) or "templates"
    return None


def _workflow(args: argparse.Namespace) -> WalmartWorkflow:
    profile_id = _resolve_profile(args, include_templates=True)
    content_source = getattr(args, "content_source", None)
    content_format = getattr(args, "content_format", "product-result")
    if content_source and content_format == "json":
        content_lookup = ContentLookup.from_json(content_source)
    elif content_source:
        content_lookup = ContentLookup.from_walmart_product_result(content_source)
    else:
        content_lookup = None
    provider = (
        OpenAIContentProvider(model=getattr(args, "model", "gpt-5-mini"))
        if getattr(args, "content_provider", "existing") == "openai" else None
    )
    settings = Settings.load(args.settings)
    if getattr(args, "batch_prefix", None):
        settings = replace(settings, batch_prefix=args.batch_prefix)
    return WalmartWorkflow(
        settings, TemplateRegistry(args.registry),
        args.template_dir, args.job_dir, getattr(args, "task_id", None),
        content_lookup=content_lookup, content_provider=provider,
        content_source_path=content_source,
        profile_id=profile_id,
    )


def _validate_audit_profile(audit: AuditLog, profile_id: str | None) -> None:
    if audit.profile_id:
        if profile_id != audit.profile_id:
            raise ValueError(f"Job directory requires --profile {audit.profile_id}")
    elif profile_id:
        raise ValueError(
            "Existing job directory is not profile-bound; continue with its original "
            "manual configuration or use a new job directory"
        )


def _resolve_output_prefix(output_prefix: str | None, run_date: str | None) -> str:
    if output_prefix:
        return output_prefix
    selected_date = date.fromisoformat(run_date) if run_date else date.today()
    return selected_date.strftime("%m.%d")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Walmart XLSX automation workflow")
    sub = parser.add_subparsers(dest="command", required=True)

    fingerprint = sub.add_parser("fingerprint", help="Print a workbook structure fingerprint")
    fingerprint.add_argument("file")
    fingerprint.add_argument("--writable-sheet", action="append", default=[])

    profiles = sub.add_parser("profiles", help="List configured user profiles")
    profiles.add_argument("--profiles-file", default="config/profiles.json")
    profiles.add_argument("--validate", action="store_true")

    for command in ("preview", "prepare", "build"):
        item = sub.add_parser(command)
        item.add_argument("--input", required=True)
        item.add_argument("--profile", help="User profile id from config/profiles.json")
        item.add_argument("--profiles-file", default="config/profiles.json")
        item.add_argument("--settings")
        item.add_argument("--registry")
        item.add_argument("--template-dir")
        item.add_argument("--job-dir", required=True)
        item.add_argument("--task-id")
        item.add_argument("--batch-prefix", help="Override the configured batch prefix for this run")
        item.add_argument("--content-source", help="Prior Walmart product result used as content lookup")
        item.add_argument(
            "--content-format", choices=("product-result", "json"), default="product-result"
        )
        item.add_argument("--content-provider", choices=("existing", "openai"), default="existing")
        item.add_argument("--model", default="gpt-5-mini")
        if command == "prepare":
            item.add_argument("--scan-round", type=int, default=1)
        if command == "build":
            item.add_argument("--scan-result", required=True)
            item.add_argument("--ean-pool", required=True)
            item.add_argument("--price-source", required=True)
            item.add_argument(
                "--price-format", choices=("product-result", "price-workbook"),
                default="price-workbook",
            )
            item.add_argument("--output-prefix")
            item.add_argument("--run-date", help="ISO date used for the default MM.DD prefix")

    scan = sub.add_parser("erp-scan", help="Upload an approved scan file to the ERP scanner")
    scan.add_argument("--file", required=True)
    scan.add_argument("--profile", help="User profile id from config/profiles.json")
    scan.add_argument("--profiles-file", default="config/profiles.json")
    scan.add_argument("--settings")
    scan.add_argument("--selectors", default="config/erp_selectors.json")
    scan.add_argument("--profile-dir", required=True)
    scan.add_argument("--output-dir", required=True)
    scan.add_argument("--round", type=int, required=True)
    scan.add_argument("--manifest", help="Defaults to scan_manifest.json beside the upload file")
    scan.add_argument("--headless", action="store_true")

    rewrite = sub.add_parser("rewrite", help="Rewrite only fields blocked by an ERP scan")
    rewrite.add_argument("--scan-result", required=True)
    rewrite.add_argument("--content-source", required=True)
    rewrite.add_argument("--job-dir", required=True)
    rewrite.add_argument("--profile", help="User profile id from config/profiles.json")
    rewrite.add_argument("--profiles-file", default="config/profiles.json")
    rewrite.add_argument("--settings")
    rewrite.add_argument("--model", default="gpt-5-mini")

    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        if args.command == "fingerprint":
            print(json.dumps(
                workbook_fingerprint(args.file, set(args.writable_sheet)),
                ensure_ascii=False, indent=2,
            ))
            return 0
        if args.command == "profiles":
            catalog = ProfileCatalog(args.profiles_file)
            result = []
            for profile_id, profile in sorted(catalog.profiles.items()):
                if args.validate:
                    catalog.validate(profile_id)
                result.append({
                    "id": profile_id,
                    "name": profile.display_name,
                    "settings": str(profile.settings_path),
                    "registry": str(profile.registry_path),
                    "template_dir": str(profile.template_dir),
                    "status": "VALID" if args.validate else "NOT_VALIDATED",
                })
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 0
        if args.command == "preview":
            print(_workflow(args).preview(args.input))
            return 0
        if args.command == "prepare":
            print(json.dumps(
                {
                    key: str(value)
                    for key, value in _workflow(args).prepare(
                        args.input, scan_round=args.scan_round
                    ).items()
                },
                ensure_ascii=False, indent=2,
            ))
            return 0
        if args.command == "build":
            lookup = (
                PriceLookup.from_walmart_product_result(args.price_source)
                if args.price_format == "product-result"
                else PriceLookup.from_price_workbook(args.price_source)
            )
            outputs = _workflow(args).build(
                args.input,
                args.scan_result,
                lookup,
                args.ean_pool,
                _resolve_output_prefix(args.output_prefix, args.run_date),
            )
            print(json.dumps({key: str(value) for key, value in outputs.items()}, ensure_ascii=False, indent=2))
            return 0
        if args.command == "erp-scan":
            profile_id = _resolve_profile(args, include_templates=False)
            settings = Settings.load(args.settings)
            scan_file = Path(args.file)
            if scan_file.name != "违规词排查.xlsx":
                raise ValueError("ERP upload is restricted to a file named 违规词排查.xlsx")
            manifest_path = Path(args.manifest) if args.manifest else scan_file.parent / "scan_manifest.json"
            if not manifest_path.exists():
                raise ValueError("scan_manifest.json is required to prove the upload file and round")
            manifest = load_json(manifest_path)
            manifest_profile = manifest.get("profile_id")
            if manifest_profile != profile_id:
                raise ValueError(
                    f"Scan manifest requires profile {manifest_profile or 'unbound'}"
                )
            if int(manifest.get("round_number", 0)) != args.round:
                raise ValueError("ERP --round does not match scan_manifest.json")
            if sha256_file(scan_file) != manifest.get("scan_file_sha256"):
                raise ValueError("ERP upload file does not match scan_manifest.json")
            scanner = ErpSensitiveScanner(settings.erp_url, load_json(args.selectors))
            findings = scanner.scan(
                args.file, args.output_dir, profile_dir=args.profile_dir, headed=not args.headless
            )
            for finding in findings:
                finding.round_number = args.round
            result_path = Path(args.output_dir) / "scan_result.json"
            result_path.write_text(
                json.dumps(
                    {
                        "round_number": args.round,
                        "profile_id": manifest_profile,
                        "scan_file": str(scan_file.resolve()),
                        "scan_file_sha256": manifest["scan_file_sha256"],
                        "content_file": manifest.get("content_file"),
                        "content_sha256": manifest.get("content_sha256"),
                        "findings": [asdict(item) for item in findings],
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
            print(result_path)
            return 0
        if args.command == "rewrite":
            profile_id = _resolve_profile(args, include_templates=False)
            settings = Settings.load(args.settings)
            findings, round_number, evidence = load_scan_result(args.scan_result)
            if round_number >= settings.max_rewrite_rounds:
                raise WorkflowError(
                    f"Round {round_number} is the final round; the job requires manual review"
                )
            threshold = settings.risk_order[settings.risk_threshold]
            blocking = [
                item
                for item in findings
                if settings.risk_order.get(item.risk_level, threshold + 1) > threshold
            ]
            if not blocking:
                raise WorkflowError("The scan result has no finding above the configured threshold")
            source = Path(args.content_source)
            expected_content_hash = evidence.get("content_sha256")
            if expected_content_hash and sha256_file(source) != expected_content_hash:
                raise WorkflowError(
                    "The rewrite content does not match the content submitted for sensitive scan"
                )
            audit_path = Path(args.job_dir) / "audit.json"
            if not audit_path.exists():
                raise WorkflowError("rewrite requires an existing prepared job audit.json")
            audit = AuditLog.load(audit_path)
            _validate_audit_profile(audit, profile_id)
            evidence_profile = evidence.get("profile_id")
            if evidence_profile != profile_id:
                raise WorkflowError(
                    f"Scan result requires profile {evidence_profile or 'unbound'}"
                )
            lookup = ContentLookup.from_json(str(source))
            provider = OpenAIContentProvider(model=args.model)
            rewritten = rewrite_findings(lookup, blocking, provider)
            next_round = round_number + 1
            output = Path(args.job_dir) / "working" / f"content_round_{next_round:02d}.json"
            rewritten.save(str(output))
            report = output.with_name(f"rewrite_round_{next_round:02d}.json")
            report.write_text(
                json.dumps(
                    {
                        "source_round": round_number,
                        "next_round": next_round,
                        "scan_result_sha256": sha256_file(args.scan_result),
                        "source_content_sha256": sha256_file(source),
                        "output_content_sha256": sha256_file(output),
                        "rewrites": [asdict(item) for item in blocking],
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
            audit.state = WorkflowState.REWRITING
            audit.add_input(f"scan_result_round_{round_number:02d}", args.scan_result)
            audit.add_input(f"content_round_{round_number:02d}", source)
            audit.add_output(f"content_round_{next_round:02d}", output)
            audit.add_output(f"rewrite_report_round_{next_round:02d}", report)
            audit.event(
                "content_rewritten",
                source_round=round_number,
                next_round=next_round,
                count=len(blocking),
            )
            audit.save(audit_path)
            print(json.dumps({"content": str(output), "report": str(report)}, ensure_ascii=False, indent=2))
            return 0
        return 1
    except (WorkflowError, ValueError, RuntimeError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
