from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import yaml


@dataclass(frozen=True)
class RulesConfig:
    data: dict[str, Any]

    @staticmethod
    def load(path: Path) -> "RulesConfig":
        if path.suffix.lower() in {".yml", ".yaml"}:
            return RulesConfig(data=yaml.safe_load(path.read_text(encoding="utf-8")) or {})
        return RulesConfig(data=json.loads(path.read_text(encoding="utf-8")))


def get_rule(config: RulesConfig, rule_id: str, default: Any) -> Any:
    rules = config.data.get("rules", {})
    return rules.get(rule_id, default)

