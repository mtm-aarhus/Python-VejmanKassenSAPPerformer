from __future__ import annotations

from dataclasses import dataclass
from typing import Optional
import requests
from datetime import datetime

from pez_auth import PEZ
from pez_token_cache import PEZTokenCache


@dataclass
class PEZConfig:
    base_url: str = PEZ
    x_bpid: str = "bp_aarhus"
    x_locale: str = "da"


class PEZClient:
    """Post internal PEZ invoice comments using the shared token cache."""

    def __init__(self, orchestrator_connection, config: Optional[PEZConfig] = None) -> None:
        self.config = config or PEZConfig()
        self.token_cache = PEZTokenCache(orchestrator_connection)

    def add_internal_comment(self, case_uuid: str, comment: str) -> None:
        url = f"{self.config.base_url}/rest/tickets/cases/{case_uuid}/comments"
        headers = {
            "accept": "application/json, text/plain, */*",
            "x-bpid": self.config.x_bpid,
            "x-gltlocale": self.config.x_locale,
            "content-type": "application/json;charset=UTF-8",
            "priority": "u=1, i",
        }
        with requests.Session() as session:
            response = self.token_cache.request(
                session, "POST", url, headers=headers,
                json={"comment": comment, "isInternal": True}, timeout=30,
            )
            response.raise_for_status()

    @staticmethod
    def format_faktura_comment(
        order_number: str,
        tilladelsestype: str | None,
        totalpris,
        startdato=None,
        slutdato=None,
        antal_dage=None,
    ) -> str:
        ts = (tilladelsestype or "").strip() or "ukendt tilladelsestype"

        # Format price
        price_txt = "ukendt pris"
        if totalpris is not None:
            try:
                p = float(str(totalpris).replace(",", "."))
                price_txt = f"{p:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            except Exception:
                price_txt = str(totalpris)

        # Format dates
        def format_date(d):
            if not d:
                return None
            if isinstance(d, datetime):
                return d.strftime("%d-%m-%Y")
            try:
                return datetime.strptime(str(d), "%Y-%m-%d").strftime("%d-%m-%Y")
            except Exception:
                return str(d)

        start = format_date(startdato)
        slut = format_date(slutdato)

        period_txt = ""
        days = int(antal_dage)
        dag_label = "dag" if days == 1 else "dage"
        period_txt = f" ({start} → {slut}, {days} {dag_label})"

        return f"Faktura sendt med ordrenummer {order_number} for {ts}{period_txt} på {price_txt} kr."