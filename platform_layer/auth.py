"""Abstrakcja nad autentykacją użytkownika.

Dla MVP: stały user 'local_user'. W Databricks Apps / Azure AD: odczyt z nagłówków HTTP.
"""
from __future__ import annotations

import os
from abc import ABC, abstractmethod
from dataclasses import dataclass
from typing import Optional

from platform_layer.config import load_config


@dataclass
class CurrentUser:
    username: str
    email: Optional[str] = None
    team: Optional[str] = None


class AuthBackend(ABC):
    @abstractmethod
    def get_current_user(self) -> CurrentUser:
        ...


class LocalAuth(AuthBackend):
    """Lokalna auth — wartość z env lub domyślna."""

    def get_current_user(self) -> CurrentUser:
        return CurrentUser(
            username=os.environ.get("APP_LOCAL_USER", "local_user"),
            email=os.environ.get("APP_LOCAL_EMAIL"),
            team=os.environ.get("APP_LOCAL_TEAM", "default"),
        )


# ---- factory ----

_auth_instance: Optional[AuthBackend] = None


def get_auth() -> AuthBackend:
    global _auth_instance
    if _auth_instance is not None:
        return _auth_instance
    cfg = load_config()
    if cfg.auth_backend == "local":
        _auth_instance = LocalAuth()
    elif cfg.auth_backend == "databricks":
        raise NotImplementedError("Databricks auth — do zaimplementowania dla deploymentu")
    elif cfg.auth_backend == "azure_ad":
        raise NotImplementedError("Azure AD auth — do zaimplementowania dla deploymentu")
    else:
        _auth_instance = LocalAuth()
    return _auth_instance


def get_current_user() -> CurrentUser:
    return get_auth().get_current_user()
