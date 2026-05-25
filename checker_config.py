#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
checker_config.py — Валидация конфигурации правил без Pydantic.
Использует dataclasses + ручные проверки.
Рекомендация из технического аудита (Perplexity, май 2025).
"""
import re
from dataclasses import dataclass, field
from typing import List, Optional, Dict, Any

# ── Допустимые множества ──────────────────────────────────────────────────────
VALID_TYPES = {
    "section_presence", "text_must_contain_any", "text_must_contain_all",
    "text_must_match_regex", "forbidden_text", "forbidden_text_if",
    "count_pattern_min", "numeric_range_check", "conditional_text_check",
    "cross_section_consistency", "numeric_vs_text_consistency", "date_method_check",
}
VALID_SEVERITIES = {"critical", "major", "warning", "minor"}

# Допустимые значения section — движок RuleEngine ожидает строго этот набор.
# Помогает отлавливать опечатки (inputdata вместо input_data и т.п.).
VALID_SECTIONS = {
    "any", "title_page", "analysis", "input_data",
    "method_name", "risk_values", "conclusion", "appendices",
}


@dataclass
class RuleCondition:
    object_class_in: Optional[List[str]] = None

    @classmethod
    def from_dict(cls, d: Dict) -> "RuleCondition":
        return cls(object_class_in=d.get("object_class_in"))


@dataclass
class Rule:
    id: str
    group: str
    description: str
    type: str
    severity: str
    section: str = "any"
    # regex-поля
    title_regex: Optional[str] = None
    regex: Optional[str] = None
    pattern: Optional[str] = None
    condition_regex: Optional[str] = None
    conclusion_positive_regex: Optional[str] = None
    conclusion_negative_regex: Optional[str] = None
    # list-поля
    must_contain_any: List[str] = field(default_factory=list)
    must_contain_all: List[str] = field(default_factory=list)
    forbidden: List[str] = field(default_factory=list)
    required_if_condition: List[str] = field(default_factory=list)
    # числовые/прочие
    min_count: Optional[int] = None
    max_value: Optional[float] = None
    min_value: Optional[float] = None
    threshold: Optional[float] = None
    check: Optional[str] = None
    method_id: Optional[str] = None
    valid_from: Optional[str] = None
    reference: Optional[str] = None
    section_hint: Optional[str] = None   # подсказка по разделу отчёта (для XLSX)
    condition: Optional[RuleCondition] = None

    @classmethod
    def from_dict(cls, d: Dict) -> "Rule":
        cond_raw = d.get("condition")
        return cls(
            id=d.get("id", ""),
            group=d.get("group", ""),
            description=d.get("description", ""),
            type=d.get("type", ""),
            severity=d.get("severity", ""),
            section=d.get("section", "any"),
            title_regex=d.get("title_regex"),
            regex=d.get("regex"),
            pattern=d.get("pattern"),
            condition_regex=d.get("condition_regex"),
            conclusion_positive_regex=d.get("conclusion_positive_regex"),
            conclusion_negative_regex=d.get("conclusion_negative_regex"),
            must_contain_any=d.get("must_contain_any") or [],
            must_contain_all=d.get("must_contain_all") or [],
            forbidden=d.get("forbidden") or [],
            required_if_condition=d.get("required_if_condition") or [],
            min_count=d.get("min_count"),
            max_value=d.get("max_value"),
            min_value=d.get("min_value"),
            threshold=d.get("threshold"),
            check=d.get("check"),
            method_id=d.get("method_id"),
            valid_from=d.get("valid_from"),
            reference=d.get("reference"),
            section_hint=d.get("section_hint"),
            condition=RuleCondition.from_dict(cond_raw) if cond_raw else None,
        )

    def validate(self) -> List[str]:
        """Возвращает список ошибок валидации для этого правила."""
        errors: List[str] = []
        rid = self.id or "<без id>"

        for req in ("id", "description"):
            if not getattr(self, req, None):
                errors.append(f"{rid}: отсутствует обязательное поле '{req}'")

        if self.type not in VALID_TYPES:
            errors.append(
                f"{rid}: неизвестный тип '{self.type}' "
                f"(допустимые: {sorted(VALID_TYPES)})"
            )
        if self.severity not in VALID_SEVERITIES:
            errors.append(
                f"{rid}: неизвестный уровень '{self.severity}' "
                f"(допустимые: {sorted(VALID_SEVERITIES)})"
            )

        # Проверяем компилируемость regex-полей
        for fname in ("title_regex", "regex", "pattern",
                       "condition_regex", "conclusion_positive_regex",
                       "conclusion_negative_regex"):
            pat = getattr(self, fname, None)
            if pat:
                try:
                    re.compile(pat)
                except re.error as e:
                    errors.append(f"{rid}.{fname}: плохое регулярное выражение — {e}")

        for fname in ("must_contain_any", "must_contain_all",
                       "forbidden", "required_if_condition"):
            for j, pat in enumerate(getattr(self, fname, []) or []):
                try:
                    re.compile(pat)
                except re.error as e:
                    errors.append(f"{rid}.{fname}[{j}]: плохое регулярное выражение — {e}")

        # Проверка допустимости section (ловит опечатки inputdata vs input_data).
        # cross_section_consistency не использует поле section напрямую — пропускаем.
        if self.type != "cross_section_consistency":
            if self.section and self.section not in VALID_SECTIONS:
                errors.append(
                    f"{rid}: неизвестный section '{self.section}' "
                    f"(допустимые: {sorted(VALID_SECTIONS)})"
                )

        # Для критичных правил section_hint обязателен — иначе в Excel
        # колонка «Раздел / Глава отчёта» останется пустой для важного замечания.
        if self.severity == "critical" and not self.section_hint:
            errors.append(
                f"{rid}: для критичного правила обязательно поле 'section_hint' "
                f"(подсказка по разделу отчёта для колонки XLSX)"
            )

        return errors


@dataclass
class RulesMeta:
    version: str = ""
    updated: Optional[str] = None
    applicable_to: Optional[str] = None
    description: Optional[str] = None

    @classmethod
    def from_dict(cls, d: Dict) -> "RulesMeta":
        return cls(
            version=str(d.get("version", "")),
            updated=d.get("updated"),
            applicable_to=d.get("applicable_to"),
            description=d.get("description"),
        )


@dataclass
class RulesConfig:
    meta: RulesMeta
    rules: List[Rule]

    @classmethod
    def from_dict(cls, raw: Dict) -> "RulesConfig":
        meta = RulesMeta.from_dict(raw.get("meta") or {})
        rules = [Rule.from_dict(r) for r in (raw.get("rules") or [])]
        return cls(meta=meta, rules=rules)

    def validate(self) -> List[str]:
        """Полная валидация конфига. Возвращает список ошибок."""
        errors: List[str] = []
        if not self.rules:
            errors.append("Конфиг не содержит ни одного правила")
        for rule in self.rules:
            errors.extend(rule.validate())
        # Проверяем уникальность id
        ids = [r.id for r in self.rules]
        dupes = {i for i in ids if ids.count(i) > 1}
        if dupes:
            errors.append(f"Дублирующиеся id правил: {sorted(dupes)}")
        return errors
