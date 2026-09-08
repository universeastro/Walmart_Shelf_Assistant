from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from walmart_xlsx_automation.config import Settings, load_json
from walmart_xlsx_automation.template_registry import TemplateRegistry


@dataclass(frozen=True, slots=True)
class UserProfile:
    profile_id: str
    display_name: str
    settings_path: Path
    registry_path: Path
    template_dir: Path


class ProfileCatalog:
    def __init__(self, path: str | Path):
        self.path = Path(path).resolve()
        raw = load_json(self.path)
        entries = raw.get("profiles")
        if not isinstance(entries, dict) or not entries:
            raise ValueError(f"Profile catalog has no profiles: {self.path}")
        self.profiles = {
            profile_id: self._load_profile(profile_id, data)
            for profile_id, data in entries.items()
        }

    def _load_profile(self, profile_id: str, data: Any) -> UserProfile:
        if not isinstance(data, dict):
            raise ValueError(f"Profile {profile_id!r} must be an object")
        required = ("display_name", "settings", "registry", "template_dir")
        missing = [key for key in required if not data.get(key)]
        if missing:
            raise ValueError(f"Profile {profile_id!r} is missing: {', '.join(missing)}")

        def resolve(value: str) -> Path:
            path = Path(value)
            return path.resolve() if path.is_absolute() else (self.path.parent / path).resolve()

        return UserProfile(
            profile_id=profile_id,
            display_name=str(data["display_name"]),
            settings_path=resolve(str(data["settings"])),
            registry_path=resolve(str(data["registry"])),
            template_dir=resolve(str(data["template_dir"])),
        )

    def get(self, profile_id: str) -> UserProfile:
        try:
            return self.profiles[profile_id]
        except KeyError as exc:
            choices = ", ".join(sorted(self.profiles))
            raise ValueError(
                f"Unknown profile {profile_id!r}. Available profiles: {choices}"
            ) from exc

    def validate(self, profile_id: str) -> UserProfile:
        profile = self.get(profile_id)
        Settings.load(profile.settings_path)
        registry = TemplateRegistry(profile.registry_path)
        required_templates = {"product", "logistics", "sensitive_scan", "custom_sku"}
        missing = required_templates - set(registry.templates)
        if missing:
            raise ValueError(
                f"Profile {profile_id!r} registry is missing templates: "
                f"{', '.join(sorted(missing))}"
            )
        for template_id, spec in registry.templates.items():
            registry.validate(
                template_id,
                profile.template_dir / spec.filename,
                strict_hash=True,
            )
        return profile
