"""Abstrakcja nad storage szablonów i backupów.

Dla MVP: lokalna implementacja na dysku. Późniejsze implementacje:
- Azure Blob Storage
- Databricks Unity Catalog Volume

Kod aplikacji używa wyłącznie `get_storage()` i metod interfejsu.
"""
from __future__ import annotations

import os
import json
import time
from abc import ABC, abstractmethod
from datetime import datetime, timedelta
from pathlib import Path
from typing import Optional

from templates.model import Template
from platform_layer.config import AppConfig, load_config


class StorageBackend(ABC):
    """Abstract interface dla storage."""

    @abstractmethod
    def list_templates(self, owner: Optional[str] = None) -> list[Template]:
        ...

    @abstractmethod
    def save_template(self, template: Template) -> None:
        ...

    @abstractmethod
    def load_template(self, name: str, owner: Optional[str] = None) -> Optional[Template]:
        ...

    @abstractmethod
    def delete_template(self, name: str, owner: Optional[str] = None) -> bool:
        ...

    @abstractmethod
    def backup_original(self, file_bytes: bytes, filename: str, user: str) -> str:
        """Zapisz oryginał, zwróć identyfikator/ścieżkę backupu."""
        ...

    @abstractmethod
    def cleanup_old_backups(self, retention_days: int) -> int:
        """Usuń backupy starsze niż retention_days, zwróć liczbę usuniętych."""
        ...


class LocalStorage(StorageBackend):
    """Lokalny storage — katalogi na dysku."""

    def __init__(self, data_dir: str):
        self.data_dir = Path(data_dir)
        self.templates_dir = self.data_dir / "templates"
        self.backups_dir = self.data_dir / "backups"
        self.templates_dir.mkdir(parents=True, exist_ok=True)
        self.backups_dir.mkdir(parents=True, exist_ok=True)

    def _template_path(self, owner: Optional[str], name: str) -> Path:
        """Ścieżka do pliku szablonu.

        Struktura: templates/{owner}/{name}.json (owner może być None → 'default').
        """
        owner_dir = self.templates_dir / (owner or "default")
        owner_dir.mkdir(parents=True, exist_ok=True)
        # Normalizuj nazwę pliku
        safe = "".join(c if c.isalnum() or c in "-_" else "_" for c in name)
        return owner_dir / f"{safe}.json"

    def list_templates(self, owner: Optional[str] = None) -> list[Template]:
        templates: list[Template] = []
        if owner is not None:
            dirs = [self.templates_dir / owner]
        else:
            dirs = [d for d in self.templates_dir.iterdir() if d.is_dir()]
        for d in dirs:
            if not d.exists():
                continue
            for p in d.glob("*.json"):
                try:
                    templates.append(Template.from_json(p.read_text(encoding="utf-8")))
                except Exception:
                    continue
        return templates

    def save_template(self, template: Template) -> None:
        template.updated_at = Template.now_iso()
        path = self._template_path(template.owner, template.name)
        path.write_text(template.to_json(), encoding="utf-8")

    def load_template(self, name: str, owner: Optional[str] = None) -> Optional[Template]:
        path = self._template_path(owner, name)
        if not path.exists():
            return None
        try:
            return Template.from_json(path.read_text(encoding="utf-8"))
        except Exception:
            return None

    def delete_template(self, name: str, owner: Optional[str] = None) -> bool:
        path = self._template_path(owner, name)
        if path.exists():
            path.unlink()
            return True
        return False

    def backup_original(self, file_bytes: bytes, filename: str, user: str) -> str:
        ts = datetime.utcnow().strftime("%Y%m%d_%H%M%S")
        safe_user = "".join(c if c.isalnum() or c in "-_" else "_" for c in user)
        safe_name = "".join(c if c.isalnum() or c in "-_." else "_" for c in filename)
        # Struktura: backups/YYYYMMDD/USER__FILENAME__TS.ext
        day_dir = self.backups_dir / datetime.utcnow().strftime("%Y%m%d")
        day_dir.mkdir(parents=True, exist_ok=True)
        target = day_dir / f"{safe_user}__{ts}__{safe_name}"
        target.write_bytes(file_bytes)
        return str(target)

    def cleanup_old_backups(self, retention_days: int) -> int:
        cutoff = datetime.utcnow() - timedelta(days=retention_days)
        removed = 0
        for day_dir in self.backups_dir.iterdir():
            if not day_dir.is_dir():
                continue
            try:
                dir_date = datetime.strptime(day_dir.name, "%Y%m%d")
            except ValueError:
                continue
            if dir_date < cutoff:
                for f in day_dir.iterdir():
                    try:
                        f.unlink()
                        removed += 1
                    except Exception:
                        pass
                try:
                    day_dir.rmdir()
                except OSError:
                    pass
        return removed


# ---- singleton factory ----

_storage_instance: Optional[StorageBackend] = None


def get_storage() -> StorageBackend:
    global _storage_instance
    if _storage_instance is not None:
        return _storage_instance
    cfg = load_config()
    if cfg.storage_backend == "local":
        _storage_instance = LocalStorage(cfg.local_data_dir)
    elif cfg.storage_backend == "azure_blob":
        raise NotImplementedError("Azure Blob storage — do zaimplementowania dla deploymentu")
    elif cfg.storage_backend == "databricks_volume":
        raise NotImplementedError("Databricks Volume storage — do zaimplementowania dla deploymentu")
    else:
        _storage_instance = LocalStorage(cfg.local_data_dir)
    return _storage_instance
