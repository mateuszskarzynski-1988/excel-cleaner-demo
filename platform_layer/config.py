"""Konfiguracja środowiska — decyduje, które implementacje storage/auth użyć."""
from __future__ import annotations

import os
from dataclasses import dataclass


@dataclass
class AppConfig:
    env: str                    # local | azure | databricks
    storage_backend: str        # local | azure_blob | databricks_volume
    auth_backend: str           # local | azure_ad | databricks
    local_data_dir: str         # katalog dla trybu local
    backup_retention_days: int


def load_config() -> AppConfig:
    env = os.environ.get("APP_ENV", "local").lower()

    if env == "local":
        storage = "local"
        auth = "local"
    elif env == "databricks":
        storage = "databricks_volume"
        auth = "databricks"
    elif env == "azure":
        storage = "azure_blob"
        auth = "azure_ad"
    else:
        storage = "local"
        auth = "local"

    return AppConfig(
        env=env,
        storage_backend=storage,
        auth_backend=auth,
        local_data_dir=os.environ.get("APP_DATA_DIR", "./data"),
        backup_retention_days=int(os.environ.get("APP_BACKUP_DAYS", "30")),
    )
