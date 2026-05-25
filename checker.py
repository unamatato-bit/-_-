#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
АС «ПожРиск-Check» — Автоматизированная проверка отчётов по пожарному риску
=============================================================================
Нормативная база:
  - СП 505.1311500.2021
  - Приказ МЧС РФ от 14.11.2022 №1140 (здания Ф1–Ф4)
  - Приказ МЧС РФ от 26.06.2024 №533  (производственные объекты)
  - ФЗ-123, ПП РФ №1084

Область применения: ТОЛЬКО здания (не газопроводы, не площадные объекты).

Использование:
  python checker.py --file report.docx --rules rules/rules_1140_buildings.yaml
  python checker.py --folder ./reports/ --out output/
  python checker.py --file report.docx --rules rules/rules_1140_buildings.yaml --xlsx

Зависимости (pip install):
  python-docx, pdfplumber, pyyaml, openpyxl, colorama
"""

import argparse
import re
import sys
import os
import json
import math
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import yaml

# ─────────────────────────── Опциональные импорты ───────────────────────────
try:
    from docx import Document as DocxDocument
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import pdfplumber
    HAS_PDF = True
except ImportError:
    HAS_PDF = False

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

try:
    from colorama import Fore, Style, init as colorama_init
    colorama_init(autoreset=True)
    HAS_COLOR = True
except ImportError:
    HAS_COLOR = False
    class Fore:
        RED = GREEN = YELLOW = CYAN = WHITE = RESET = ""
    class Style:
        BRIGHT = RESET_ALL = ""

# ═════════════════════════════════════════════════════════════════════════════
# КОНСТАНТЫ
# ═════════════════════════════════════════════════════════════════════════════

VERSION = "1.4.0"

SEVERITY_ORDER = {"critical": 0, "major": 1, "warning": 2, "minor": 3}
SEVERITY_LABELS = {
    "critical": "КРИТИЧНО",
    "major":    "ВАЖНО",
    "warning":  "ПРЕДУПРЕЖДЕНИЕ",
    "minor":    "РЕКОМЕНДАЦИЯ",
}

# Ключевые слова для автоопределения разделов
SECTION_PATTERNS = {
    "title_page": [
        r"(?i)(титульн|расчет.{0,30}пожарн|оценк.{0,20}пожарн.{0,20}риск)",
    ],
    "analysis": [
        r"(?i)анализ.{0,20}пожарн.{0,20}опасност",
    ],
    "input_data": [
        r"(?i)исходн.{0,20}данн",
    ],
    "method_name": [
        r"(?i)(наименовани.{0,20}(использ|применяем|применён).{0,20}методик|методик.{0,20}использ)",
    ],
    "risk_values": [
        r"(?i)(значени.{0,30}(расчётн|расчетн).{0,30}(риск|пожарн)|расчётн.{0,20}величин.{0,20}риск)",
    ],
    "conclusion": [
        r"(?i)вывод.{0,30}(соответстви|несоответстви)",
    ],
    "appendices": [
        r"(?i)приложени",
    ],
}

FUNC_CLASS_PATTERN = re.compile(
    r"(?i)\b(Ф[1-5](?:\.[1-6])?)\b"
)

RISK_VALUE_PATTERNS = [
    # «Q_в = 1,5 · 10^-7»  «Q_в = 3.2×10⁻⁷» — с явным маркером «Q_в» или «риск»
    # ВАЖНО: .{0,80}? — НЕ ЖАДНЫЙ квантификатор, чтобы захватывать ПЕРВОЕ
    # число после Q_в, а не последнее (иначе можно захватить пороговое 10⁻⁶)
    re.compile(
        r"(?i)(?:Q_?в|индивидуальн.{0,30}риск).{0,80}?"
        r"([\d.,]+)\s*[·×\*×·]\s*10\s*[\^]?\s*[-−–ˉ]\s*(\d+)",
        re.DOTALL,
    ),
    # «Q_в = 3.5 · 10-7» — дефис/тире без ^
    re.compile(
        r"(?i)(?:Q_?в|индивидуальн.{0,30}риск).{0,80}?"
        r"([\d.,]+)\s*[·×\*×·]\s*10\s*[-−–ˉ]\s*(\d+)",
        re.DOTALL,
    ),
    # «1.5e-7» / «1.5E-7»
    re.compile(
        r"(?i)(?:Q_?в|риск).{0,50}?([\d.]+)\s*[eEеЕ][-−–](\d+)",
        re.DOTALL,
    ),
]


# ═════════════════════════════════════════════════════════════════════════════
# СТРУКТУРЫ ДАННЫХ
# ═════════════════════════════════════════════════════════════════════════════

@dataclass
class Finding:
    rule_id:     str
    group:       str
    description: str
    severity:    str
    status:      str          # "PASS" | "FAIL" | "WARNING" | "SKIP"
    comment:     str = ""
    reference:   str = ""
    excerpt:     str = ""     # фрагмент текста, где найдена проблема
    section_hint: str = ""    # на какой раздел/главу отчёта указывает правило


@dataclass
class ParsedReport:
    raw_text:    str = ""
    sections:    Dict[str, str] = field(default_factory=dict)
    func_classes: List[str] = field(default_factory=list)
    report_date:  Optional[datetime] = None
    risk_values:  List[float] = field(default_factory=list)
    source_file:  str = ""


# ═════════════════════════════════════════════════════════════════════════════
# ПАРСЕР ДОКУМЕНТОВ
# ═════════════════════════════════════════════════════════════════════════════

class DocumentParser:
    """Извлекает текст и структуру из DOCX / PDF."""

    def parse(self, path: str) -> ParsedReport:
        ext = Path(path).suffix.lower()
        if ext == ".docx":
            return self._parse_docx(path)
        elif ext == ".pdf":
            return self._parse_pdf(path)
        else:
            raise ValueError(f"Неподдерживаемый формат: {ext}")

    # ── DOCX ─────────────────────────────────────────────────────────────────
    def _parse_docx(self, path: str) -> ParsedReport:
        if not HAS_DOCX:
            raise RuntimeError("python-docx не установлен. Запустите: pip install python-docx")
        doc = DocxDocument(path)
        report = ParsedReport(source_file=path)
        paragraphs_text = []
        current_section = "unknown"
        report.sections[current_section] = ""

        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            paragraphs_text.append(text)

            # Определяем, является ли абзац заголовком раздела
            is_heading = (
                para.style.name.lower().startswith("heading")
                or para.style.name.lower().startswith("заголов")
                or (len(text) < 200 and text.isupper())
            )
            if is_heading:
                matched_section = self._match_section_key(text)
                if matched_section:
                    current_section = matched_section
                    if current_section not in report.sections:
                        report.sections[current_section] = ""
                    continue

            report.sections[current_section] = report.sections.get(current_section, "") + "\n" + text

        report.raw_text = "\n".join(paragraphs_text)
        report.func_classes = self._extract_func_classes(report.raw_text)
        report.risk_values  = self._extract_risk_values(report.raw_text)
        report.report_date  = self._extract_date(report.raw_text)
        return report

    # ── PDF ──────────────────────────────────────────────────────────────────
    def _parse_pdf(self, path: str) -> ParsedReport:
        if not HAS_PDF:
            raise RuntimeError("pdfplumber не установлен. Запустите: pip install pdfplumber")
        report = ParsedReport(source_file=path)
        all_text = []
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    all_text.append(page_text)
        report.raw_text = "\n".join(all_text)
        # Для PDF используем упрощённое разбиение по регулярным выражениям
        report.sections = self._split_text_to_sections(report.raw_text)
        report.func_classes = self._extract_func_classes(report.raw_text)
        report.risk_values  = self._extract_risk_values(report.raw_text)
        report.report_date  = self._extract_date(report.raw_text)
        return report

    # ── Вспомогательные методы ───────────────────────────────────────────────
    def _match_section_key(self, heading_text: str) -> Optional[str]:
        for key, patterns in SECTION_PATTERNS.items():
            for pat in patterns:
                if re.search(pat, heading_text):
                    return key
        return None

    def _split_text_to_sections(self, text: str) -> Dict[str, str]:
        """Грубое разбиение для PDF/plain-text — по ключевым фразам разделов.

        Правила переключения раздела:
        - Строка считается заголовком ТОЛЬКО если она короче 120 символов
          И содержит паттерн раздела.
        - Текст заголовочной строки тоже добавляется в контент раздела,
          чтобы реквизиты, стоящие в той же строке, не терялись.
        - Строки вида «Приложение 1 — Поэтажный план» НЕ переключают раздел
          повторно: раздел уже 'appendices', повторное переключение не нужно.
        """
        sections: Dict[str, str] = {"unknown": ""}
        lines = text.splitlines()
        current = "unknown"
        for line in lines:
            stripped = line.strip()
            if not stripped:
                continue
            matched = self._match_section_key(stripped) if len(stripped) < 120 else None
            if matched and matched != current:
                current = matched
                sections.setdefault(current, "")
            # Всегда добавляем текст строки в текущий раздел
            sections[current] = sections.get(current, "") + "\n" + stripped
        return sections

    def _extract_func_classes(self, text: str) -> List[str]:
        found = list(set(FUNC_CLASS_PATTERN.findall(text)))
        return found

    # Контекстные слова, указывающие что значение — это ПОРОГ, а не расчётный риск
    _THRESHOLD_CONTEXT = re.compile(
        r"(?i)(допустим|нормативн|порог|не превышает|установлен|не более|предел)",
    )

    # Строки, где с высокой вероятностью указана дата именно отчёта
    _DATE_LINE_PREFERRED = re.compile(
        r"(?i)(отч[её]т|дата\s*(составлени|отч[её]та)|"
        r"расч[её]т\s+по\s+оценке\s+пожарного\s+риска)"
    )

    # Строки, относящиеся к НПА — исключаем при поиске даты отчёта
    _NPA_CONTEXT = re.compile(
        r"(?i)(постановлени|приказ|пп\s*рф|\bфз\b|федеральн.{0,10}закон"
        r"|сп\s*505|№\s*1084|№\s*1140|№\s*533|№\s*404)"
    )

    def _extract_risk_values(self, text: str) -> List[float]:
        """Извлекает числовые значения пожарного риска из текста.

        Пропускает значения, стоящие в контексте «допустимого/порогового»
        значения (например, «не превышает 1·10⁻⁶»), чтобы не путать
        нормативный порог с расчётным результатом.
        """
        seen_positions = set()
        values = []
        for pat in RISK_VALUE_PATTERNS:
            for m in pat.finditer(text):
                if m.start() in seen_positions:
                    continue
                seen_positions.add(m.start())
                # Проверяем контекст двумя способами:
                # 1) 120 символов ДО начала совпадения — ловит «не превышает X»
                # 2) Текст внутри самого совпадения — ловит жадный захват
                #    вида «Q_в ... не превышает допустимого ... 10-6»
                context_before = text[max(0, m.start() - 120):m.start()]
                context_match  = m.group(0)
                if self._THRESHOLD_CONTEXT.search(context_before):
                    continue
                if self._THRESHOLD_CONTEXT.search(context_match):
                    continue
                try:
                    mantissa = float(m.group(1).replace(",", "."))
                    exponent = int(m.group(2))
                    values.append(mantissa * 10 ** (-exponent))
                except (ValueError, IndexError):
                    pass
        return values

    def _extract_date(self, text: str) -> Optional[datetime]:
        """Извлекает дату отчёта, отделяя её от дат НПА.

        Алгоритм (три прохода):
        1. Строки с признаками шапки/даты отчёта, без упоминания НПА.
        2. Любые строки без упоминания НПА.
        3. Фолбэк — глобальный поиск по всему тексту (старое поведение).
        """
        lines = text.splitlines()

        def _parse_line(line: str) -> Optional[datetime]:
            m = re.search(r"(\d{2})[./](\d{2})[./](20\d{2})", line)
            if m:
                try:
                    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
                except ValueError:
                    pass
            m = re.search(r"(20\d{2})\s*[гG]", line)
            if m:
                try:
                    return datetime(int(m.group(1)), 1, 1)
                except ValueError:
                    pass
            return None

        # 1. Предпочтительные строки (шапка/дата отчёта) — без контекста НПА
        for line in lines:
            if not self._DATE_LINE_PREFERRED.search(line):
                continue
            if self._NPA_CONTEXT.search(line):
                continue
            dt = _parse_line(line)
            if dt:
                return dt

        # 2. Любые строки — но пропускаем строки с НПА
        for line in lines:
            if self._NPA_CONTEXT.search(line):
                continue
            dt = _parse_line(line)
            if dt:
                return dt

        # 3. Фолбэк: старое поведение по всему тексту
        m = re.search(r"(\d{2})[./](\d{2})[./](20\d{2})", text)
        if m:
            try:
                return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except ValueError:
                pass
        m = re.search(r"(20\d{2})\s*[гG]", text)
        if m:
            try:
                return datetime(int(m.group(1)), 1, 1)
            except ValueError:
                pass
        return None


# ═════════════════════════════════════════════════════════════════════════════
# ДВИЖОК ПРАВИЛ
# ═════════════════════════════════════════════════════════════════════════════

class RuleEngine:
    """Выполняет набор правил из YAML-конфига по разобранному отчёту."""

    def __init__(self, rules_config: Dict[str, Any]):
        self.rules = rules_config.get("rules", [])

    def run(self, report: ParsedReport) -> List[Finding]:
        findings: List[Finding] = []
        for rule in self.rules:
            finding = self._apply_rule(rule, report)
            findings.append(finding)
        return sorted(findings, key=lambda f: SEVERITY_ORDER.get(f.severity, 99))

    # ── Диспетчер типов правил ────────────────────────────────────────────────
    def _apply_rule(self, rule: Dict, report: ParsedReport) -> Finding:
        rule_type = rule.get("type", "")
        # Проверка условия (condition) — пропускаем правило, если не применимо
        if not self._check_condition(rule, report):
            return self._finding(rule, "SKIP", "Правило неприменимо к данному объекту")

        if rule_type == "section_presence":
            return self._check_section_presence(rule, report)
        elif rule_type == "text_must_contain_any":
            return self._check_text_contains_any(rule, report)
        elif rule_type == "text_must_contain_all":
            return self._check_text_contains_all(rule, report)
        elif rule_type == "text_must_match_regex":
            return self._check_text_match_regex(rule, report)
        elif rule_type == "forbidden_text":
            return self._check_forbidden_text(rule, report)
        elif rule_type == "forbidden_text_if":
            return self._check_forbidden_text(rule, report)
        elif rule_type == "count_pattern_min":
            return self._check_count_pattern(rule, report)
        elif rule_type == "numeric_range_check":
            return self._check_numeric_range(rule, report)
        elif rule_type == "conditional_text_check":
            return self._check_conditional_text(rule, report)
        elif rule_type == "cross_section_consistency":
            return self._check_cross_consistency(rule, report)
        elif rule_type == "numeric_vs_text_consistency":
            return self._check_numeric_vs_text(rule, report)
        elif rule_type == "date_method_check":
            return self._check_date_method(rule, report)
        else:
            return self._finding(rule, "SKIP", f"Тип правила '{rule_type}' не реализован")

    # ── Реализации проверок ───────────────────────────────────────────────────
    def _check_section_presence(self, rule: Dict, report: ParsedReport) -> Finding:
        pattern = rule.get("title_regex", "")
        # Проверяем и в ключах sections, и в полном тексте
        for key in report.sections:
            if re.search(pattern, key):
                return self._finding(rule, "PASS", f"Раздел найден: '{key}'")
        if re.search(pattern, report.raw_text):
            return self._finding(rule, "PASS", "Раздел найден в тексте")
        # Дополнительно ищем required_phrases
        return self._finding(rule, "FAIL", "Раздел не обнаружен в документе")

    def _check_text_contains_any(self, rule: Dict, report: ParsedReport) -> Finding:
        target_text = self._get_target_text(rule, report)
        patterns = rule.get("must_contain_any", [])
        for pat in patterns:
            m = re.search(pat, target_text)
            if m:
                excerpt = target_text[max(0, m.start()-30):m.end()+50].replace("\n", " ")
                return self._finding(rule, "PASS", "", excerpt=excerpt[:120])
        return self._finding(rule, "FAIL", "Обязательный элемент не найден в тексте")

    def _check_text_contains_all(self, rule: Dict, report: ParsedReport) -> Finding:
        target_text = self._get_target_text(rule, report)
        patterns = rule.get("must_contain_all", [])
        missing = []
        for pat in patterns:
            if not re.search(pat, target_text):
                missing.append(pat[:60])
        if missing:
            return self._finding(rule, "FAIL",
                f"Не найдены обязательные элементы: {'; '.join(missing)}")
        return self._finding(rule, "PASS")

    def _check_text_match_regex(self, rule: Dict, report: ParsedReport) -> Finding:
        target_text = self._get_target_text(rule, report)
        pattern = rule.get("regex", "")
        m = re.search(pattern, target_text, re.DOTALL)
        if m:
            excerpt = target_text[max(0, m.start()-20):m.end()+60].replace("\n", " ")
            return self._finding(rule, "PASS", "", excerpt=excerpt[:120])
        return self._finding(rule, "FAIL", "Обязательный шаблон не найден")

    def _check_forbidden_text(self, rule: Dict, report: ParsedReport) -> Finding:
        target_text = self._get_target_text(rule, report)
        forbidden_list = rule.get("forbidden", [])
        for pat in forbidden_list:
            m = re.search(pat, target_text)
            if m:
                excerpt = target_text[max(0, m.start()-30):m.end()+60].replace("\n", " ")
                return self._finding(rule, "FAIL",
                    f"Найден запрещённый элемент: «{m.group(0)[:80]}»",
                    excerpt=excerpt[:120])
        return self._finding(rule, "PASS", "Запрещённых элементов не найдено")

    def _check_count_pattern(self, rule: Dict, report: ParsedReport) -> Finding:
        target_text = self._get_target_text(rule, report)
        pattern = rule.get("pattern", "")
        min_count = rule.get("min_count", 1)
        found = re.findall(pattern, target_text)
        count = len(found)
        if count >= min_count:
            return self._finding(rule, "PASS", f"Найдено вхождений: {count} (требуется ≥ {min_count})")
        return self._finding(rule, "FAIL",
            f"Найдено вхождений: {count}, требуется ≥ {min_count}")

    def _check_numeric_range(self, rule: Dict, report: ParsedReport) -> Finding:
        if not report.risk_values:
            return self._finding(rule, "WARNING",
                "Числовые значения риска не извлечены — проверьте вручную")
        max_val = rule.get("max_value", 1.0)
        min_val = rule.get("min_value", 0.0)
        bad = [v for v in report.risk_values if v > max_val or v < min_val]
        if bad:
            return self._finding(rule, "FAIL",
                f"Значения риска вне допустимого диапазона: "
                f"{[f'{v:.2e}' for v in bad]}")
        return self._finding(rule, "PASS",
            f"Значения риска в диапазоне: {[f'{v:.2e}' for v in report.risk_values]}")

    def _check_conditional_text(self, rule: Dict, report: ParsedReport) -> Finding:
        target_text = self._get_target_text(rule, report)
        cond_regex = rule.get("condition_regex", "")
        if not re.search(cond_regex, target_text):
            return self._finding(rule, "SKIP", "Условие не выполнено — правило не применяется")
        for req in rule.get("required_if_condition", []):
            if not re.search(req, target_text):
                return self._finding(rule, "FAIL",
                    "Условие выполнено, но обязательный ответный элемент отсутствует")
        return self._finding(rule, "PASS")

    def _check_cross_consistency(self, rule: Dict, report: ParsedReport) -> Finding:
        check_name = rule.get("check", "")
        if check_name == "aupt_presence_consistent":
            texts = [report.sections.get(s, "") for s in rule.get("sections", [])]
            combined = " ".join(texts)
            # «Присутствует» — АУПТ указана как установленная (после тире или "тип")
            # НЕ считаем «присутствующей» фразы вида «АУПТ не предусмотрена»,
            # «вероятность срабатывания АУПТ — АУПТ отсутствует» и т.п.
            aupt_present = bool(re.search(
                r"(?i)(?:АУПТ|автоматическ.{0,30}пожаротушени)"
                r"(?!\s*(?:не\s+(?:предусмотрен|установлен|требу|учитыва)|отсутству|нет))",
                combined
            ))
            # Дополнительно исключаем ситуацию, когда все упоминания АУПТ — отрицательные
            all_aupt_mentions = re.findall(
                r"(?i)(?:АУПТ|автоматическ.{0,30}пожаротушени).{0,60}", combined)
            negative_markers = re.compile(
                r"(?i)(не\s+(?:предусмотрен|установлен|требу|учитыва)|отсутству|нет|без\s+АУПТ)")
            if all_aupt_mentions and all(negative_markers.search(m) for m in all_aupt_mentions):
                aupt_present = False  # все упоминания — отрицательные
            aupt_absent = bool(re.search(
                r"(?i)(не предусмотрен.{0,20}(?:АУПТ|пожаротушени)"
                r"|АУПТ.{0,20}(?:отсутству|не установлен|не предусмотрен)"
                r"|без.{0,10}АУПТ)",
                combined))
            if aupt_present and aupt_absent:
                return self._finding(rule, "FAIL",
                    "Противоречие: в разных разделах АУПТ одновременно упомянута "
                    "как установленная и как отсутствующая — необходимо согласовать данные")
        return self._finding(rule, "PASS")

    def _check_numeric_vs_text(self, rule: Dict, report: ParsedReport) -> Finding:
        threshold = rule.get("threshold", 1e-6)
        pos_regex = rule.get("conclusion_positive_regex", "")
        neg_regex = rule.get("conclusion_negative_regex", "")
        conclusion_text = report.sections.get("conclusion", "")
        if not conclusion_text:
            conclusion_text = report.raw_text
        is_positive = bool(re.search(pos_regex, conclusion_text))
        is_negative = bool(re.search(neg_regex, conclusion_text))
        if not report.risk_values:
            return self._finding(rule, "WARNING",
                "Числовые значения риска не извлечены автоматически — "
                "согласованность числа и вывода требует ручной проверки")
        max_risk = max(report.risk_values)
        if max_risk <= threshold and is_negative:
            return self._finding(rule, "FAIL",
                f"Несогласованность: расчётный риск ({max_risk:.2e}) ≤ 10⁻⁶, "
                f"но в выводе присутствует формулировка 'несоответствует'")
        if max_risk > threshold and is_positive:
            return self._finding(rule, "FAIL",
                f"Несогласованность: расчётный риск ({max_risk:.2e}) > 10⁻⁶, "
                f"но в выводе присутствует формулировка 'соответствует'")
        if not is_positive and not is_negative:
            return self._finding(rule, "WARNING",
                "Вывод о соответствии/несоответствии в разделе 'Вывод' не обнаружен — "
                "проверьте раздел вручную")
        return self._finding(rule, "PASS",
            f"Расчётный риск ({max_risk:.2e}) и текст вывода согласованы")

    def _check_date_method(self, rule: Dict, report: ParsedReport) -> Finding:
        method_id = rule.get("method_id", "")
        valid_from_str = rule.get("valid_from", "")
        if not report.report_date or not valid_from_str:
            return self._finding(rule, "SKIP", "Дата отчёта не определена — проверьте вручную")
        try:
            valid_from = datetime.strptime(valid_from_str, "%Y-%m-%d")
        except ValueError:
            return self._finding(rule, "SKIP", "Некорректный формат даты в правиле")
        if report.report_date < valid_from:
            return self._finding(rule, "WARNING",
                f"Дата отчёта ({report.report_date.strftime('%d.%m.%Y')}) раньше вступления "
                f"методики №{method_id} в силу ({valid_from_str}). "
                f"Уточните, по какой методике выполнен расчёт.")
        return self._finding(rule, "PASS")

    # ── Вспомогательные методы ────────────────────────────────────────────────
    def _get_target_text(self, rule: Dict, report: ParsedReport) -> str:
        section_key = rule.get("section", "any")
        if section_key == "any":
            return report.raw_text
        return report.sections.get(section_key, report.raw_text)

    def _check_condition(self, rule: Dict, report: ParsedReport) -> bool:
        condition = rule.get("condition")
        if not condition:
            return True
        obj_class_in = condition.get("object_class_in", [])
        if obj_class_in:
            for fc in report.func_classes:
                base = fc[:2]  # «Ф1», «Ф2» …
                if fc in obj_class_in or base in obj_class_in:
                    return True
            # Если классы в отчёте вообще не определены — не пропускаем
            if not report.func_classes:
                return True  # применяем правило с предупреждением
            return False
        return True

    def _finding(self, rule: Dict, status: str,
                 comment: str = "", excerpt: str = "") -> Finding:
        return Finding(
            rule_id=rule.get("id", "UNKNOWN"),
            group=rule.get("group", ""),
            description=rule.get("description", ""),
            severity=rule.get("severity", "minor"),
            status=status,
            comment=comment,
            reference=rule.get("reference", ""),
            excerpt=excerpt,
            section_hint=rule.get("section_hint", ""),
        )


# ═════════════════════════════════════════════════════════════════════════════
# ФОРМИРОВАНИЕ ОТЧЁТА О ПРОВЕРКЕ
# ═════════════════════════════════════════════════════════════════════════════

class ReportFormatter:

    @staticmethod
    def to_console(findings: List[Finding], report: ParsedReport):
        """Цветной вывод в терминал."""
        total = len([f for f in findings if f.status != "SKIP"])
        fails = [f for f in findings if f.status == "FAIL"]
        warns = [f for f in findings if f.status == "WARNING"]
        passes = [f for f in findings if f.status == "PASS"]

        print("\n" + "═" * 72)
        print(f"  АС «ПожРиск-Check» v{VERSION}  |  {Path(report.source_file).name}")
        print("═" * 72)
        if report.func_classes:
            print(f"  Классы ФПО: {', '.join(report.func_classes)}")
        if report.risk_values:
            print(f"  Значения риска: {[f'{v:.2e}' for v in report.risk_values]}")
        print("─" * 72)

        groups = {}
        for f in findings:
            groups.setdefault(f.group, []).append(f)

        for group, group_findings in groups.items():
            print(f"\n  ▶ {group.upper()}")
            for f in group_findings:
                if f.status == "SKIP":
                    continue
                sev = f.severity
                icon = {"PASS": "✓", "FAIL": "✗", "WARNING": "⚠"}.get(f.status, "?")
                color = {
                    "PASS": Fore.GREEN,
                    "FAIL": Fore.RED if sev == "critical" else Fore.YELLOW,
                    "WARNING": Fore.CYAN,
                }.get(f.status, "")
                label = SEVERITY_LABELS.get(sev, sev).upper()
                print(f"  {color}{icon} [{f.rule_id}] {f.description}{Style.RESET_ALL if HAS_COLOR else ''}")
                if f.comment:
                    print(f"      → {f.comment}")
                if f.excerpt:
                    print(f"      фрагмент: «{f.excerpt[:80]}»")
                if f.status == "FAIL":
                    print(f"      НПА: {f.reference}")

        print("\n" + "─" * 72)
        print(f"  ИТОГО: {total} проверок  |  "
              f"{Fore.RED}{len(fails)} ошибок{Style.RESET_ALL if HAS_COLOR else ''}  |  "
              f"{Fore.CYAN}{len(warns)} предупреждений{Style.RESET_ALL if HAS_COLOR else ''}  |  "
              f"{Fore.GREEN}{len(passes)} пройдено{Style.RESET_ALL if HAS_COLOR else ''}")
        print("═" * 72 + "\n")

    @staticmethod
    def to_xlsx(findings: List[Finding], report: ParsedReport,
                out_path: str) -> str:
        """Сохраняет отчёт о проверке в XLSX."""
        if not HAS_XLSX:
            print("  [!] openpyxl не установлен. Пропускаем экспорт в XLSX.")
            return ""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Результаты проверки"

        # Стили
        COLORS = {
            "critical": "FFC7C7",
            "major":    "FFE4A0",
            "warning":  "FFF3CD",
            "minor":    "E8F5E9",
            "PASS":     "D4EDDA",
            "SKIP":     "F0F0F0",
        }
        header_fill  = PatternFill("solid", fgColor="2E5090")
        header_font  = Font(bold=True, color="FFFFFF", size=11)
        bold_font    = Font(bold=True, size=10)
        normal_font  = Font(size=10)
        center_align = Alignment(horizontal="center", vertical="top", wrap_text=True)
        left_wrap    = Alignment(horizontal="left",   vertical="top", wrap_text=True)
        thin_border  = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin"))

        # Шапка (добавлен столбец «Раздел отчёта» между Статусом и Комментарием)
        headers = [
            "#",
            "ID правила",
            "Группа",
            "Описание замечания",
            "Уровень",
            "Статус",
            "Раздел / Глава отчёта",   # ← новый столбец
            "Комментарий / Фрагмент",
            "НПА / Ссылка",
        ]
        ws.append(headers)
        for col_idx, cell in enumerate(ws[1], 1):
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center_align
            cell.border = thin_border

        # Ширины колонок (добавлена ширина для «Раздел / Глава»)
        col_widths = [5, 28, 18, 52, 14, 12, 28, 55, 40]
        for i, w in enumerate(col_widths, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = w

        # Данные
        row_num = 2
        for idx, f in enumerate(findings, 1):
            status_label = {
                "PASS": "✓ ОК", "FAIL": "✗ ОШИБКА",
                "WARNING": "⚠ ВНИМАНИЕ", "SKIP": "— н/п",
            }.get(f.status, f.status)
            comment_text = f.comment
            if f.excerpt:
                comment_text += f"\n→ фрагмент: «{f.excerpt[:100]}»"

            row = [
                idx,
                f.rule_id,
                f.group,
                f.description,
                SEVERITY_LABELS.get(f.severity, f.severity),
                status_label,
                f.section_hint or "",    # ← Раздел / Глава отчёта
                comment_text,
                f.reference,
            ]
            ws.append(row)

            # Цвет строки
            if f.status == "PASS":
                fill_color = COLORS["PASS"]
            elif f.status == "SKIP":
                fill_color = COLORS["SKIP"]
            else:
                fill_color = COLORS.get(f.severity, "FFFFFF")
            fill = PatternFill("solid", fgColor=fill_color)

            for cell in ws[row_num]:
                cell.fill = fill
                cell.font = bold_font if f.status == "FAIL" else normal_font
                cell.alignment = center_align if cell.column <= 2 else left_wrap
                cell.border = thin_border
            row_num += 1

        # Сводный лист
        ws2 = wb.create_sheet("Сводка")
        fails  = [f for f in findings if f.status == "FAIL"]
        warns  = [f for f in findings if f.status == "WARNING"]
        passes = [f for f in findings if f.status == "PASS"]

        summary_rows = [
            ["АС «ПожРиск-Check»", f"v{VERSION}"],
            ["Файл отчёта:", Path(report.source_file).name],
            ["Дата проверки:", datetime.now().strftime("%d.%m.%Y %H:%M")],
            [],
            ["Классы ФПО:", ", ".join(report.func_classes) or "не определено"],
            ["Значения риска:",
             ", ".join(f"{v:.2e}" for v in report.risk_values) or "не извлечены"],
            [],
            ["Всего правил проверено:", len([f for f in findings if f.status != "SKIP"])],
            ["Ошибок (FAIL):",         len(fails)],
            ["Предупреждений:",        len(warns)],
            ["Успешно (PASS):",        len(passes)],
            [],
            ["Критичных ошибок:",
             len([f for f in fails if f.severity == "critical"])],
            ["Важных ошибок:",
             len([f for f in fails if f.severity == "major"])],
        ]
        for row_data in summary_rows:
            ws2.append(row_data)

        ws2.column_dimensions["A"].width = 30
        ws2.column_dimensions["B"].width = 50

        wb.save(out_path)
        return out_path

    @staticmethod
    def to_json(findings: List[Finding], report: ParsedReport, out_path: str) -> str:
        data = {
            "meta": {
                "tool": f"АС ПожРиск-Check v{VERSION}",
                "checked_at": datetime.now().isoformat(),
                "source_file": report.source_file,
                "func_classes": report.func_classes,
                "risk_values": [f"{v:.2e}" for v in report.risk_values],
            },
            "summary": {
                "total": len([f for f in findings if f.status != "SKIP"]),
                "fail": len([f for f in findings if f.status == "FAIL"]),
                "warning": len([f for f in findings if f.status == "WARNING"]),
                "pass": len([f for f in findings if f.status == "PASS"]),
                "critical_fails": len(
                    [f for f in findings if f.status == "FAIL" and f.severity == "critical"]
                ),
            },
            "findings": [
                {
                    "id": f.rule_id,
                    "group": f.group,
                    "description": f.description,
                    "severity": f.severity,
                    "status": f.status,
                    "comment": f.comment,
                    "excerpt": f.excerpt,
                    "reference": f.reference,
                    "section_hint": f.section_hint,
                }
                for f in findings
            ],
        }
        with open(out_path, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=2)
        return out_path


# ═════════════════════════════════════════════════════════════════════════════
# CLI
# ═════════════════════════════════════════════════════════════════════════════

# Допустимые значения для валидации YAML
_VALID_TYPES = {
    "section_presence", "text_must_contain_any", "text_must_contain_all",
    "text_must_match_regex", "forbidden_text", "forbidden_text_if",
    "count_pattern_min", "numeric_range_check", "conditional_text_check",
    "cross_section_consistency", "numeric_vs_text_consistency", "date_method_check",
}
_VALID_SEVERITIES = {"critical", "major", "warning", "minor"}


def validate_rules_config(config: Dict) -> List[str]:
    """Валидирует структуру загруженного YAML с правилами.

    Возвращает список строк с описанием ошибок конфигурации.
    Пустой список означает, что конфиг корректен.
    """
    errors: List[str] = []

    if not isinstance(config, dict):
        return ["Корень YAML должен быть словарём (dict)"]

    rules = config.get("rules")
    if not rules:
        return ["Отсутствует или пуст ключ 'rules'"]
    if not isinstance(rules, list):
        return ["Ключ 'rules' должен быть списком"]

    for i, rule in enumerate(rules):
        rid = rule.get("id", f"правило[{i}]")
        # Обязательные поля
        for req_field in ("id", "description", "severity"):
            if not rule.get(req_field):
                errors.append(f"{rid}: отсутствует обязательное поле '{req_field}'")
        # Тип правила
        rtype = rule.get("type", "")
        if rtype not in _VALID_TYPES:
            errors.append(
                f"{rid}: неизвестный тип правила '{rtype}' "
                f"(допустимые: {sorted(_VALID_TYPES)})"
            )
        # Серьёзность
        sev = rule.get("severity", "")
        if sev not in _VALID_SEVERITIES:
            errors.append(
                f"{rid}: неизвестный уровень серьёзности '{sev}' "
                f"(допустимые: {sorted(_VALID_SEVERITIES)})"
            )
        # Проверяем что regex-поля компилируются
        for regex_field in ("title_regex", "regex", "pattern",
                            "condition_regex", "conclusion_positive_regex",
                            "conclusion_negative_regex"):
            pat = rule.get(regex_field)
            if pat:
                try:
                    re.compile(pat)
                except re.error as e:
                    errors.append(f"{rid}.{regex_field}: некорректное регулярное выражение — {e}")
        for list_field in ("must_contain_any", "must_contain_all",
                           "forbidden", "required_if_condition"):
            for j, pat in enumerate(rule.get(list_field) or []):
                try:
                    re.compile(pat)
                except re.error as e:
                    errors.append(f"{rid}.{list_field}[{j}]: некорректное регулярное выражение — {e}")

    return errors


def load_rules(rules_path: str) -> Dict:
    """Загружает, валидирует и возвращает конфигурацию правил из YAML.

    Использует двойную валидацию:
    1. checker_config.RulesConfig (dataclass-схема) — строгая проверка типов и полей.
    2. validate_rules_config() — дополнительные регулярные выражения и семантика.

    При ошибках конфигурации выводит предупреждения, но не прерывает работу.
    При критических ошибках структуры (нет ключа 'rules') — прерывает.
    """
    with open(rules_path, "r", encoding="utf-8") as fh:
        config = yaml.safe_load(fh)

    # ── Уровень 1: dataclass-валидация через checker_config ──────────────────
    try:
        from checker_config import RulesConfig
        cfg_obj = RulesConfig.from_dict(config)
        schema_errors = cfg_obj.validate()
        if schema_errors:
            print(f"\n{'─'*60}")
            print(f"  [!] Ошибки схемы в файле правил: {rules_path}")
            print(f"      (валидация: checker_config.RulesConfig.validate)")
            print(f"{'─'*60}")
            for err in schema_errors:
                print(f"  ✗  {err}")
            print(f"{'─'*60}\n")
    except ImportError:
        pass  # checker_config.py отсутствует — продолжаем без строгой схемы

    # ── Уровень 2: legacy-валидация через validate_rules_config ─────────────
    errors = validate_rules_config(config)
    if errors:
        print(f"\n{'─'*60}")
        print(f"  [!] Найдены ошибки в файле правил: {rules_path}")
        print(f"{'─'*60}")
        for err in errors:
            print(f"  ✗  {err}")
        print(f"{'─'*60}\n")
        if not config.get("rules"):
            raise ValueError(
                f"Файл правил не содержит ключ 'rules': {rules_path}"
            )

    return config


def check_single_file(
    file_path: str,
    rules_path: str,
    out_dir: str,
    export_xlsx: bool = True,
    export_json: bool = True,
    verbose: bool = True,
) -> List[Finding]:
    parser = DocumentParser()
    report = parser.parse(file_path)

    rules_config = load_rules(rules_path)
    rules_version = (rules_config.get("meta") or {}).get("version", "?")
    engine = RuleEngine(rules_config)
    findings = engine.run(report)

    if verbose:
        print(f"  [версия ядра: {VERSION}  |  версия правил: {rules_version}]")
        ReportFormatter.to_console(findings, report)

    stem = Path(file_path).stem
    os.makedirs(out_dir, exist_ok=True)

    if export_xlsx:
        xlsx_path = os.path.join(out_dir, f"{stem}_check.xlsx")
        saved = ReportFormatter.to_xlsx(findings, report, xlsx_path)
        if saved:
            print(f"  → XLSX сохранён: {saved}")

    if export_json:
        json_path = os.path.join(out_dir, f"{stem}_check.json")
        ReportFormatter.to_json(findings, report, json_path)
        print(f"  → JSON сохранён: {json_path}")

    return findings


def main():
    parser = argparse.ArgumentParser(
        description="АС «ПожРиск-Check» — проверка отчётов по пожарному риску",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Примеры:
  python checker.py --file report.docx
  python checker.py --file report.docx --rules rules/rules_1140_buildings.yaml
  python checker.py --folder ./reports/ --out ./output/
  python checker.py --file report.docx --no-json      (только XLSX, без JSON)
  python checker.py --file report.docx --no-xlsx      (только JSON, без XLSX)

По умолчанию создаются оба файла результата (XLSX и JSON).
        """,
    )
    parser.add_argument("--file",   help="Путь к файлу отчёта (DOCX или PDF)")
    parser.add_argument("--folder", help="Папка с отчётами для пакетной проверки")
    parser.add_argument("--rules",  default="rules/rules_1140_buildings.yaml",
                        help="Путь к файлу правил YAML (по умолчанию: rules/rules_1140_buildings.yaml)")
    parser.add_argument("--out",    default="output",
                        help="Папка для сохранения результатов (по умолчанию: output/)")
    # По умолчанию сохраняем оба формата; флаги --no-xlsx / --no-json отключают.
    parser.add_argument("--no-xlsx", dest="xlsx", action="store_false", default=True,
                        help="НЕ экспортировать результаты в XLSX (по умолчанию XLSX создаётся)")
    parser.add_argument("--no-json", dest="json", action="store_false", default=True,
                        help="НЕ экспортировать результаты в JSON (по умолчанию JSON создаётся)")
    parser.add_argument("--quiet",  action="store_true",
                        help="Не выводить результаты в терминал")
    args = parser.parse_args()

    if not args.file and not args.folder:
        parser.print_help()
        sys.exit(1)

    if not os.path.exists(args.rules):
        print(f"\n  [ОШИБКА] Файл правил не найден: {args.rules}")
        print(f"  Убедитесь, что файл '{Path(args.rules).name}' находится в папке "
              f"'{Path(args.rules).parent}' рядом со скриптом.")
        print(f"  Скачать правила: rules_1140_buildings.yaml из комплекта ПожРиск-Check\n")
        sys.exit(1)

    if args.file and not os.path.exists(args.file):
        print(f"\n  [ОШИБКА] Файл отчёта не найден: {args.file}\n")
        sys.exit(1)

    if args.folder and not os.path.isdir(args.folder):
        print(f"\n  [ОШИБКА] Папка не найдена: {args.folder}\n")
        sys.exit(1)

    files_to_check = []
    if args.file:
        files_to_check.append(args.file)
    if args.folder:
        for ext in ("*.docx", "*.pdf"):
            files_to_check.extend(
                str(p) for p in Path(args.folder).glob(ext)
            )
        if not files_to_check:
            print(f"\n  [ПРЕДУПРЕЖДЕНИЕ] В папке '{args.folder}' не найдено "
                  f"ни одного файла .docx или .pdf")
            print(f"  Убедитесь, что файлы имеют расширение .docx или .pdf\n")
            sys.exit(0)

    all_results = {}
    for fpath in files_to_check:
        print(f"\n[→] Проверка: {fpath}")
        try:
            results = check_single_file(
                file_path=fpath,
                rules_path=args.rules,
                out_dir=args.out,
                export_xlsx=args.xlsx,
                export_json=args.json,
                verbose=not args.quiet,
            )
            all_results[fpath] = results
        except RuntimeError as exc:
            # Отсутствие зависимостей (python-docx, pdfplumber)
            print(f"  [ОШИБКА — зависимость не установлена] {exc}")
            print(f"  Запустите: pip install python-docx pdfplumber")
        except (ValueError, KeyError) as exc:
            print(f"  [ОШИБКА — формат файла или правил] {exc}")
        except OSError as exc:
            print(f"  [ОШИБКА — чтение файла] {exc}")
            print(f"  Убедитесь, что файл не открыт в другой программе и не повреждён.")
        except Exception as exc:
            import traceback
            print(f"  [ОШИБКА] {exc}")
            if os.environ.get("POZRISK_DEBUG"):
                print(traceback.format_exc())
            else:
                print(f"  (Для подробного трейсбека запустите с переменной: "
                      f"set POZRISK_DEBUG=1 && python checker.py ...)")

    # Итоговая статистика по пакету
    if len(files_to_check) > 1:
        print("\n" + "═" * 72)
        print("  ПАКЕТНАЯ ПРОВЕРКА — ИТОГ")
        print("─" * 72)
        for fpath, results in all_results.items():
            fails = len([f for f in results if f.status == "FAIL"])
            crit  = len([f for f in results if f.status == "FAIL" and f.severity == "critical"])
            name  = Path(fpath).name
            status_icon = "✓" if fails == 0 else "✗"
            print(f"  {status_icon}  {name:<40}  ошибок: {fails} (критичных: {crit})")
        print("═" * 72)


if __name__ == "__main__":
    main()
