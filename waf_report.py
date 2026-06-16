#!/usr/bin/env python3
"""AWS WAF Weekly Report Generator.

Authenticates via AWS SSO (named profile) and produces a Word document
summarizing a single Web ACL's activity over the last N days. Charts are
rendered with matplotlib and embedded as PNG images.

Usage:
    python waf_report.py --profile <sso-profile> --region <aws-region> \
        --from-date YYYY-MM-DD --to-date YYYY-MM-DD \
        [--account-id 123456789012] [--scope REGIONAL|CLOUDFRONT] \
        [--web-acl <name>] [--output waf_report.docx]

Any missing required input is prompted for interactively.

Data sources
------------
CloudWatch metrics  : Accurate aggregate totals (Allowed / Blocked / Counted /
                      Passed) per rule for the full reporting period.
CloudWatch Logs     : Per-request breakdowns (country / URI / IP / method /
                      terminated-rule) for the full period.  Requires WAF
                      logging to a CloudWatch log group to be enabled on the
                      selected Web ACL.  If logging is not configured the
                      breakdown sections are omitted with an explanatory note.
"""

from __future__ import annotations

import argparse
import io
import os
import re
import sys
import tempfile
import time
from collections import Counter, defaultdict
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import boto3
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from botocore.config import Config as BotoConfig
from botocore.exceptions import (
    BotoCoreError,
    ClientError,
    NoCredentialsError,
    ProfileNotFound,
)
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

# ---------------------------------------------------------------------------
# Visual identity
# ---------------------------------------------------------------------------
PALETTE = {
    "primary":   "#1F3B4D",
    "secondary": "#3E7CB1",
    "accent":    "#81A4CD",
    "highlight": "#C29545",
    "danger":    "#9C2A2A",
    "success":   "#3F704D",
    "neutral":   "#6F767E",
    "soft":      "#DCD6CE",
}
CHART_BG = "#FFFFFF"
TEXT_HEX = "2C3338"
CHART_SEQUENCE = [
    PALETTE["primary"], PALETTE["highlight"], PALETTE["secondary"],
    PALETTE["success"], PALETTE["danger"], PALETTE["accent"],
    PALETTE["neutral"], PALETTE["soft"],
]

# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------
ACCOUNT_RE      = re.compile(r"^\d{12}$")
REGION_RE       = re.compile(r"^[a-z]{2}-[a-z]+-\d+$")
PROFILE_RE      = re.compile(r"^[A-Za-z0-9._-]{1,64}$")
WEB_ACL_NAME_RE = re.compile(r"^[A-Za-z0-9_-]{1,128}$")
SCOPE_VALUES    = {"REGIONAL", "CLOUDFRONT"}
MAX_DAYS        = 30
DATE_RE         = re.compile(r"^\d{4}-\d{2}-\d{2}$")

# CloudWatch Logs Insights per-query timeout (seconds)
_CWL_QUERY_TIMEOUT = 90

# ---------------------------------------------------------------------------
# CloudWatch Logs Insights query strings for full-period breakdowns
# ---------------------------------------------------------------------------
_CWL_QUERY_COUNTRY = (
    "fields httpRequest.country as country\n"
    "| stats count(*) as requests by country\n"
    "| sort requests desc\n"
    "| limit 10"
)
_CWL_QUERY_URI = (
    "fields httpRequest.uri as uri\n"
    "| stats count(*) as requests by uri\n"
    "| sort requests desc\n"
    "| limit 20"
)
_CWL_QUERY_IP = (
    "fields httpRequest.clientIp as ip\n"
    "| stats count(*) as requests by ip\n"
    "| sort requests desc\n"
    "| limit 10"
)
_CWL_QUERY_METHOD = (
    "fields httpRequest.httpMethod as method\n"
    "| stats count(*) as requests by method\n"
    "| sort requests desc"
)
_CWL_QUERY_ACTION = (
    "fields action\n"
    "| stats count(*) as requests by action\n"
    "| sort requests desc"
)
_CWL_QUERY_TERMINATED = (
    "fields terminatingRuleId\n"
    "| filter action = 'BLOCK' or action = 'CAPTCHA' or action = 'CHALLENGE'\n"
    "| stats count(*) as terminated by terminatingRuleId\n"
    "| sort terminated desc\n"
    "| limit 10"
)


# ---------------------------------------------------------------------------
# Validation helpers
# ---------------------------------------------------------------------------
def _parse_report_date(raw: str, label: str) -> datetime:
    if not raw or not DATE_RE.match(raw):
        raise ValueError(f"Invalid {label}: expected YYYY-MM-DD.")
    try:
        return datetime.strptime(raw, "%Y-%m-%d").replace(tzinfo=timezone.utc)
    except ValueError as e:
        raise ValueError(f"Invalid {label}: {e}") from e


def _validate(value: str, pattern: re.Pattern, label: str) -> str:
    if value is None or not pattern.match(value):
        raise ValueError(f"Invalid {label}.")
    return value


_CONTROL_CHARS_RE = re.compile(r"[\x00-\x1f\x7f]")
_MAX_CELL_LEN  = 240
_MAX_LABEL_LEN = 60


def _sanitize_text(value: Any, max_len: int = _MAX_CELL_LEN) -> str:
    """Strip control chars and bound length for any AWS-sourced string."""
    if value is None:
        return "-"
    s = str(value)
    s = _CONTROL_CHARS_RE.sub(" ", s)
    if len(s) > max_len:
        s = s[: max_len - 1] + "…"
    return s


def _sanitize_label(value: Any, max_len: int = _MAX_LABEL_LEN) -> str:
    """Sanitizer for matplotlib labels — escapes $ to avoid mathtext crashes."""
    return _sanitize_text(value, max_len=max_len).replace("$", r"\$")


def _safe_print(*parts: Any) -> None:
    print(" ".join(_sanitize_text(p, max_len=512) for p in parts))


def _warn(msg: str) -> None:
    sys.stderr.write(f"warn: {_sanitize_text(msg, max_len=512)}\n")


def _prompt(label: str, validator) -> str:
    for _ in range(5):
        try:
            raw = input(f"{label}: ").strip()
        except EOFError:
            raise SystemExit("\nNo input available; aborting.")
        try:
            return validator(raw)
        except ValueError as e:
            print(f"  -> {e}")
    raise SystemExit("Too many invalid attempts.")


def _safe_output_path(raw: str) -> Path:
    """Resolve to an absolute path inside CWD; reject path traversal."""
    if not raw:
        raise ValueError("Output path is empty.")
    cwd = Path.cwd().resolve()
    candidate = (cwd / raw).resolve()
    try:
        candidate.relative_to(cwd)
    except ValueError as e:
        raise ValueError("Output path must be inside the working directory.") from e
    if candidate.suffix.lower() != ".docx":
        raise ValueError("Output filename must end with .docx")
    if candidate.is_dir():
        raise ValueError("Output path is a directory.")
    return candidate


# ---------------------------------------------------------------------------
# AWS session
# ---------------------------------------------------------------------------
def make_session(profile: Optional[str], region: str) -> boto3.Session:
    try:
        if profile:
            return boto3.Session(profile_name=profile, region_name=region)
        return boto3.Session(region_name=region)
    except ProfileNotFound as e:
        raise SystemExit(f"AWS profile not found: {e}")


def verify_identity(
    session: boto3.Session, expected_account: Optional[str]
) -> Dict[str, str]:
    sts = session.client("sts", config=BotoConfig(retries={"max_attempts": 3}))
    try:
        ident = sts.get_caller_identity()
    except (ClientError, BotoCoreError, NoCredentialsError) as e:
        raise SystemExit(
            f"AWS authentication failed: {e}\n"
            "If using SSO, run: aws sso login --profile <profile>"
        )
    actual = ident.get("Account", "")
    if expected_account and actual != expected_account:
        raise SystemExit(
            f"Account mismatch: caller={actual!r}, expected={expected_account!r}"
        )
    _safe_print(
        f"Authenticated as {ident.get('Arn', '<unknown>')} (account {actual})")
    return ident


# ---------------------------------------------------------------------------
# WAF data fetch
# ---------------------------------------------------------------------------
def list_web_acls(session: boto3.Session, scope: str) -> List[Dict[str, Any]]:
    waf = session.client("wafv2")
    out: List[Dict[str, Any]] = []
    marker: Optional[str] = None
    for _ in range(20):
        kwargs: Dict[str, Any] = {"Scope": scope, "Limit": 100}
        if marker:
            kwargs["NextMarker"] = marker
        resp = waf.list_web_acls(**kwargs)
        out.extend(resp.get("WebACLs", []))
        marker = resp.get("NextMarker")
        if not marker:
            break
    return out


def select_web_acl(
    acls: List[Dict[str, Any]], wanted: Optional[str]
) -> Dict[str, Any]:
    if not acls:
        raise SystemExit("No Web ACLs found in this account/region/scope.")
    if wanted:
        for a in acls:
            if a["Name"] == wanted:
                return a
        raise SystemExit(f"Web ACL not found: {wanted}")
    if len(acls) == 1:
        return acls[0]
    print("\nAvailable Web ACLs:")
    for i, a in enumerate(acls):
        _safe_print(f"  [{i}] {a.get('Name', '?')}  (id={a.get('Id', '?')})")
    while True:
        try:
            choice = int(input("Pick one [0]: ").strip() or "0")
            return acls[choice]
        except (ValueError, IndexError):
            print("  -> invalid choice")


def get_web_acl_detail(
    session: boto3.Session, scope: str, name: str, acl_id: str
) -> Dict[str, Any]:
    waf = session.client("wafv2")
    return waf.get_web_acl(Name=name, Scope=scope, Id=acl_id)["WebACL"]


def _parse_rule_group_arn(arn: str) -> Optional[Tuple[str, str]]:
    m = re.search(r"rulegroup/([^/]+)/([0-9a-fA-F-]{36})$", arn)
    if not m:
        return None
    return m.group(1), m.group(2)


def build_rule_breakdown(
    session: boto3.Session, scope: str, web_acl: Dict[str, Any]
) -> List[Dict[str, Any]]:
    waf = session.client("wafv2")
    rows: List[Dict[str, Any]] = []
    for r in web_acl.get("Rules", []):
        statement  = r.get("Statement", {}) or {}
        own_labels = [lbl["Name"] for lbl in r.get("RuleLabels", [])]
        if "RuleGroupReferenceStatement" in statement:
            arn    = statement["RuleGroupReferenceStatement"].get("ARN", "")
            parsed = _parse_rule_group_arn(arn)
            if parsed:
                rg_name, rg_id = parsed
                try:
                    detail    = waf.get_rule_group(
                        Name=rg_name, Scope=scope, Id=rg_id)["RuleGroup"]
                    sub_rules = detail.get("Rules", [])
                    inner_labels = [
                        lbl["Name"]
                        for sr in sub_rules
                        for lbl in sr.get("RuleLabels", [])
                    ]
                    rows.append({
                        "name":        rg_name,
                        "type":        "Customer Rule Group",
                        "rule_count":  len(sub_rules),
                        "description": (detail.get("Description") or
                                        "Customer-managed rule group.").strip(),
                        "labels":      sorted(set(own_labels + inner_labels))[:6],
                    })
                    continue
                except ClientError as e:
                    _warn(f"get_rule_group({rg_name}) failed: {e}")
            rows.append({
                "name":        r.get("Name", "rule-group-ref"),
                "type":        "Rule Group Ref",
                "rule_count":  "—",
                "description": "Referenced rule group (details unavailable).",
                "labels":      own_labels,
            })
        elif "ManagedRuleGroupStatement" in statement:
            mrg      = statement["ManagedRuleGroupStatement"]
            vendor   = mrg.get("VendorName", "AWS")
            mname    = mrg.get("Name", "")
            excluded = mrg.get("ExcludedRules", []) or []
            rows.append({
                "name":        f"{vendor}/{mname}",
                "type":        "Managed Rule Group",
                "rule_count":  (f"managed (-{len(excluded)} excluded)"
                                if excluded else "managed"),
                "description": (
                    f"AWS Managed Rule Group from vendor {vendor}. "
                    "Rules and signatures maintained by AWS/partner."),
                "labels":      own_labels,
            })
        else:
            stmt_type = next(iter(statement.keys()), "Unknown")
            rows.append({
                "name":        r.get("Name", "rule"),
                "type":        stmt_type.replace("Statement", ""),
                "rule_count":  1,
                "description": f"Inline custom rule using {stmt_type}.",
                "labels":      own_labels,
            })
    return rows


# ---------------------------------------------------------------------------
# CloudWatch metrics
# ---------------------------------------------------------------------------
def fetch_cw_metrics(
    session: boto3.Session,
    scope: str,
    web_acl: Dict[str, Any],
    start: datetime,
    end: datetime,
    region: str,
) -> Dict[str, Dict[str, int]]:
    cw           = session.client("cloudwatch")
    metric_names = [
        "AllowedRequests", "BlockedRequests",
        "CountedRequests", "PassedRequests",
    ]
    region_dim = region if scope == "REGIONAL" else "Global"
    rule_names = [r["Name"] for r in web_acl.get("Rules", [])]
    rule_names.append("ALL")

    out: Dict[str, Dict[str, int]] = defaultdict(dict)
    fatal_codes = {"AccessDenied", "AccessDeniedException"}
    for rule in rule_names:
        for metric in metric_names:
            dims = [
                {"Name": "WebACL",  "Value": web_acl["Name"]},
                {"Name": "Region",  "Value": region_dim},
                {"Name": "Rule",    "Value": rule},
            ]
            try:
                resp  = cw.get_metric_statistics(
                    Namespace="AWS/WAFV2", MetricName=metric, Dimensions=dims,
                    StartTime=start, EndTime=end,
                    Period=86400, Statistics=["Sum"],
                )
                total = sum(p.get("Sum", 0) for p in resp.get("Datapoints", []))
                out[rule][metric] = int(total)
            except ClientError as e:
                code = e.response.get("Error", {}).get("Code", "")
                if code in fatal_codes:
                    raise SystemExit(
                        f"CloudWatch {metric}/{rule}: {code} — {e}")
                _warn(f"CloudWatch {metric}/{rule}: {e}")
                out[rule][metric] = 0
    return dict(out)


def fetch_cw_daily_trend(
    session: boto3.Session,
    scope: str,
    web_acl: Dict[str, Any],
    start: datetime,
    end: datetime,
    region: str,
) -> Dict[str, List[Tuple[datetime, int]]]:
    """Fetch per-day Allowed and Blocked counts for the full reporting period."""
    cw         = session.client("cloudwatch")
    region_dim = region if scope == "REGIONAL" else "Global"
    result: Dict[str, List[Tuple[datetime, int]]] = {}
    for metric in ("AllowedRequests", "BlockedRequests"):
        dims = [
            {"Name": "WebACL",  "Value": web_acl["Name"]},
            {"Name": "Region",  "Value": region_dim},
            {"Name": "Rule",    "Value": "ALL"},
        ]
        try:
            resp   = cw.get_metric_statistics(
                Namespace="AWS/WAFV2", MetricName=metric, Dimensions=dims,
                StartTime=start, EndTime=end,
                Period=86400, Statistics=["Sum"],
            )
            points = sorted(resp.get("Datapoints", []),
                            key=lambda p: p["Timestamp"])
            result[metric] = [
                (p["Timestamp"], int(p.get("Sum", 0))) for p in points
            ]
        except ClientError as e:
            _warn(f"Daily trend {metric}: {e}")
            result[metric] = []
    return result


# ---------------------------------------------------------------------------
# CloudWatch Logs Insights — full-period breakdowns
# ---------------------------------------------------------------------------
def discover_log_group(
    session: boto3.Session, web_acl_arn: str
) -> Optional[str]:
    """Return the CloudWatch Logs group name for this Web ACL, or None."""
    waf = session.client("wafv2")
    try:
        resp         = waf.get_logging_configuration(ResourceArn=web_acl_arn)
        destinations = (
            resp.get("LoggingConfiguration", {}).get("LogDestinationConfigs") or []
        )
        for dest in destinations:
            # CWL ARN format: arn:aws:logs:<region>:<account>:log-group:<name>
            m = re.match(
                r"arn:aws[^:]*:logs:[^:]+:[^:]+:log-group:(.+)$", dest
            )
            if m:
                return m.group(1)
        return None
    except ClientError as e:
        code = e.response.get("Error", {}).get("Code", "")
        if code in {"WAFNonexistentItemException", "AccessDeniedException",
                    "WAFInvalidParameterException"}:
            _warn(f"WAF logging config unavailable ({code}); "
                  "per-request breakdowns will be omitted.")
            return None
        raise


def run_log_query(
    logs_client,
    log_group: str,
    query: str,
    start: datetime,
    end: datetime,
    timeout_s: int = _CWL_QUERY_TIMEOUT,
) -> List[List[Dict[str, str]]]:
    """Start a CWL Insights query, poll until complete, return rows or []."""
    try:
        resp = logs_client.start_query(
            logGroupName=log_group,
            startTime=int(start.timestamp()),
            endTime=int(end.timestamp()),
            queryString=query,
            limit=1000,
        )
    except ClientError as e:
        _warn(f"CWL Insights start_query: {e}")
        return []
    query_id = resp["queryId"]
    deadline = time.monotonic() + timeout_s
    while time.monotonic() < deadline:
        time.sleep(2)
        try:
            result = logs_client.get_query_results(queryId=query_id)
        except ClientError as e:
            _warn(f"CWL Insights get_query_results: {e}")
            return []
        status = result.get("status", "")
        if status == "Complete":
            return result.get("results") or []
        if status in ("Failed", "Cancelled", "Timeout"):
            _warn(f"CWL Insights query ended with status: {status}")
            return []
    _warn("CWL Insights query timed out.")
    return []


def _parse_cwl_counter(
    results: List[List[Dict[str, str]]],
    key_field: str,
    val_field: str,
) -> Counter:
    c: Counter = Counter()
    for row in results:
        row_dict = {item["field"]: item["value"] for item in row}
        k = row_dict.get(key_field) or "Unknown"
        try:
            c[k] = int(float(row_dict.get(val_field, "0")))
        except (ValueError, TypeError):
            pass
    return c


def fetch_weekly_breakdowns(
    session: boto3.Session,
    log_group: str,
    start: datetime,
    end: datetime,
) -> Dict[str, Any]:
    """Run all CWL Insights queries; return full-period breakdown counters."""
    logs = session.client("logs")
    spec = {
        "countries":            (_CWL_QUERY_COUNTRY,    "country",          "requests"),
        "uris":                 (_CWL_QUERY_URI,         "uri",              "requests"),
        "ips":                  (_CWL_QUERY_IP,          "ip",               "requests"),
        "methods":              (_CWL_QUERY_METHOD,      "method",           "requests"),
        "actions":              (_CWL_QUERY_ACTION,      "action",           "requests"),
        "terminations_by_rule": (_CWL_QUERY_TERMINATED,  "terminatingRuleId","terminated"),
    }
    counters: Dict[str, Counter] = {}
    for name, (q, key, val) in spec.items():
        print(f"  Querying {name} ...")
        rows          = run_log_query(logs, log_group, q, start, end)
        counters[name] = _parse_cwl_counter(rows, key, val)
    total = sum(counters["actions"].values())
    return {**counters, "total_requests": total, "has_data": bool(total)}


# ---------------------------------------------------------------------------
# Charts
# ---------------------------------------------------------------------------
def _style_axes(ax) -> None:
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color(PALETTE["neutral"])
    ax.tick_params(colors="#" + TEXT_HEX, labelsize=9)
    ax.title.set_color("#" + TEXT_HEX)
    for lab in (ax.xaxis.label, ax.yaxis.label):
        lab.set_color("#" + TEXT_HEX)
    ax.grid(True, axis="y", linestyle=":", alpha=0.5, color=PALETTE["neutral"])


def _to_png(fig) -> io.BytesIO:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=160,
                bbox_inches="tight", facecolor=CHART_BG)
    plt.close(fig)
    buf.seek(0)
    return buf


def chart_bar(
    title: str,
    items: List[Tuple[str, int]],
    x_label: str,
    color: str,
    horizontal: bool = True,
) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(7.0, 3.6))
    if not items:
        ax.text(0.5, 0.5, "No data available",
                ha="center", va="center", color=PALETTE["neutral"])
        ax.set_axis_off()
        return _to_png(fig)
    names = [_sanitize_label(k) for k, _ in items]
    vals  = [v for _, v in items]
    if horizontal:
        ax.barh(names[::-1], vals[::-1], color=color,
                edgecolor=PALETTE["primary"])
        ax.set_xlabel(_sanitize_label(x_label, max_len=120))
    else:
        ax.bar(names, vals, color=color, edgecolor=PALETTE["primary"])
        ax.set_ylabel(_sanitize_label(x_label, max_len=120))
        plt.xticks(rotation=30, ha="right")
    ax.set_title(_sanitize_label(title, max_len=120))
    _style_axes(ax)
    fig.tight_layout()
    return _to_png(fig)


def chart_donut(title: str, items: List[Tuple[str, int]]) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(5.5, 4.0))
    if not items or sum(v for _, v in items) == 0:
        ax.text(0.5, 0.5, "No data available",
                ha="center", va="center", color=PALETTE["neutral"])
        ax.set_axis_off()
        return _to_png(fig)
    labels = [_sanitize_label(k) for k, _ in items]
    vals   = [v for _, v in items]
    colors = (CHART_SEQUENCE * ((len(items) // len(CHART_SEQUENCE)) + 1))[:len(items)]
    _, _, autotexts = ax.pie(
        vals, labels=labels, colors=colors, autopct="%1.0f%%",
        wedgeprops={"width": 0.42, "edgecolor": "white", "linewidth": 1.5},
        textprops={"color": "#" + TEXT_HEX, "fontsize": 9},
        pctdistance=0.78,
    )
    for t in autotexts:
        t.set_color("white")
        t.set_fontsize(9)
    ax.set_title(_sanitize_label(title, max_len=120), color="#" + TEXT_HEX)
    fig.tight_layout()
    return _to_png(fig)


def chart_trend(
    title: str,
    daily_allowed: List[Tuple[datetime, int]],
    daily_blocked: List[Tuple[datetime, int]],
) -> io.BytesIO:
    """Line chart of daily Allowed vs Blocked requests over the full period."""
    fig, ax = plt.subplots(figsize=(7.0, 3.6))
    if not daily_allowed and not daily_blocked:
        ax.text(0.5, 0.5, "No data available",
                ha="center", va="center", color=PALETTE["neutral"])
        ax.set_axis_off()
        return _to_png(fig)
    if daily_allowed:
        dates_a = [d.strftime("%m/%d") for d, _ in daily_allowed]
        vals_a  = [v for _, v in daily_allowed]
        ax.plot(dates_a, vals_a, marker="o", color=PALETTE["success"],
                label="Allowed", linewidth=2)
    if daily_blocked:
        dates_b = [d.strftime("%m/%d") for d, _ in daily_blocked]
        vals_b  = [v for _, v in daily_blocked]
        ax.plot(dates_b, vals_b, marker="o", color=PALETTE["danger"],
                label="Blocked", linewidth=2)
    ax.set_title(_sanitize_label(title, max_len=120))
    ax.legend(fontsize=9)
    ax.set_xlabel("Date (UTC)")
    ax.set_ylabel("Requests")
    plt.xticks(rotation=30, ha="right")
    _style_axes(ax)
    fig.tight_layout()
    return _to_png(fig)


# ---------------------------------------------------------------------------
# Document helpers
# ---------------------------------------------------------------------------
def _set_run_color(run, hex_color: str) -> None:
    run.font.color.rgb = RGBColor.from_string(hex_color.lstrip("#"))


def _set_run_color_style(style, hex_color: str) -> None:
    style.font.color.rgb = RGBColor.from_string(hex_color.lstrip("#"))


def add_heading(doc: Document, text: str, level: int = 1):
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        _set_run_color(r, PALETTE["primary"])
        r.font.name = "Calibri"
    return h


def add_paragraph(doc: Document, text: str, *,
                  italic: bool = False, bold: bool = False,
                  size: int = 11):
    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.italic    = italic
    run.bold      = bold
    run.font.size = Pt(size)
    _set_run_color(run, TEXT_HEX)
    run.font.name = "Calibri"
    return p


def _shade_cell(cell, hex_color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd   = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color.lstrip("#"))
    tc_pr.append(shd)


def add_table(
    doc: Document,
    headers: List[str],
    rows: List[List[Any]],
    col_widths: Optional[List[float]] = None,
):
    table           = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.autofit   = False
    table.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        p   = cell.paragraphs[0]
        run = p.add_run(_sanitize_text(h, max_len=80))
        run.bold      = True
        run.font.size = Pt(10)
        _set_run_color(run, "FFFFFF")
        run.font.name = "Calibri"
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _shade_cell(cell, PALETTE["primary"])
    for ri, row in enumerate(rows):
        zebra = ri % 2 == 1
        for ci, val in enumerate(row):
            cell    = table.rows[ri + 1].cells[ci]
            cell.text = ""
            p       = cell.paragraphs[0]
            display = "-" if val is None or val == "" else _sanitize_text(val)
            run     = p.add_run(display)
            run.font.size = Pt(10)
            _set_run_color(run, TEXT_HEX)
            run.font.name = "Calibri"
            if zebra:
                _shade_cell(cell, "F4F2EE")
    if col_widths:
        for row in table.rows:
            for ci, w in enumerate(col_widths):
                row.cells[ci].width = Inches(w)
    return table


def insert_image(doc: Document, png: io.BytesIO, width_in: float = 6.2) -> None:
    doc.add_picture(png, width=Inches(width_in))
    last           = doc.paragraphs[-1]
    last.alignment = WD_ALIGN_PARAGRAPH.CENTER


# ---------------------------------------------------------------------------
# Report assembly
# ---------------------------------------------------------------------------
def _fmt_int(n: Any) -> str:
    try:
        return f"{int(n):,}"
    except (ValueError, TypeError):
        return str(n)


def _summarize_top(
    label: str, items: List[Tuple[str, int]], total: int
) -> str:
    if not items:
        return f"No {label} data available for this period."
    top_name, top_val = items[0]
    pct = (top_val / total * 100.0) if total else 0
    return (
        f"The most frequent {label} was \"{top_name}\" with "
        f"{_fmt_int(top_val)} request(s), ~{pct:.1f}% of the "
        f"{_fmt_int(total)} logged requests."
    )


def _no_logs_note(doc: Document) -> None:
    add_paragraph(
        doc,
        "WAF logging to CloudWatch Logs is not configured on this Web ACL. "
        "Enable logging and re-run to populate this section with full-period data.",
        italic=True,
    )


def build_document(
    output_path: Path,
    *,
    identity: Dict[str, str],
    region: str,
    scope: str,
    period_start: datetime,
    period_end: datetime,
    web_acl: Dict[str, Any],
    rule_breakdown: List[Dict[str, Any]],
    weekly_breakdowns: Optional[Dict[str, Any]],
    cw_metrics: Dict[str, Dict[str, int]],
    daily_trend: Dict[str, List[Tuple[datetime, int]]],
) -> None:
    days     = max(1, (period_end - period_start).days)
    has_logs = bool(weekly_breakdowns)
    total_log = weekly_breakdowns["total_requests"] if has_logs else 0

    doc   = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    _set_run_color_style(style, TEXT_HEX)

    add_heading(doc, "AWS WAF Weekly Report", level=0)

    overview_rows = [
        ["Account",                identity.get("Account", "—")],
        ["Region",                 region],
        ["Scope",                  scope],
        ["Web ACL",                web_acl.get("Name", "—")],
        ["Web ACL Id",             web_acl.get("Id", "—")],
        ["Reporting Period (UTC)",
         f"{period_start.isoformat()}  ->  {period_end.isoformat()}"],
        ["Generated (UTC)",
         datetime.now(timezone.utc).replace(microsecond=0).isoformat()],
    ]
    add_table(doc, ["Field", "Value"], overview_rows, col_widths=[1.6, 4.8])

    # ---- 1. Filters applied ----
    add_heading(doc, "Filters Applied", level=1)
    logs_note = (
        "Per-request breakdowns (country / URI / IP / HTTP method / "
        "terminated-rule) are sourced from CloudWatch Logs Insights and cover "
        "the full reporting period."
        if has_logs else
        "WAF logging to CloudWatch Logs is not enabled on this Web ACL; "
        "per-request breakdown sections are omitted."
    )
    add_paragraph(doc, (
        f"This report covers the Web ACL '{web_acl.get('Name', '—')}' "
        f"in scope {scope} and region {region}. "
        f"It includes {len(web_acl.get('Rules', []))} top-level rule(s). "
        f"All CloudWatch metric totals cover the full {days}-day reporting "
        f"period. {logs_note}"
    ))
    default_action = next(
        iter((web_acl.get("DefaultAction") or {}).keys()), "UNKNOWN")
    add_paragraph(
        doc,
        f"Default action: {default_action}.   "
        f"Capacity used: {web_acl.get('Capacity', '—')}.",
        italic=True,
    )

    # ---- 2. Request summary (CloudWatch — full period) ----
    add_heading(doc, "Request Summary", level=1)
    totals      = cw_metrics.get("ALL", {})
    allowed     = totals.get("AllowedRequests",  0)
    blocked     = totals.get("BlockedRequests",  0)
    counted     = totals.get("CountedRequests",  0)
    passed      = totals.get("PassedRequests",   0)
    grand_total = allowed + blocked + counted + passed
    block_rate  = (blocked / grand_total * 100.0) if grand_total else 0.0
    add_paragraph(doc, (
        f"Over the {days}-day reporting period the Web ACL processed "
        f"approximately {_fmt_int(grand_total)} total requests "
        f"(Allowed: {_fmt_int(allowed)}, Blocked: {_fmt_int(blocked)}, "
        f"Counted: {_fmt_int(counted)}, Passed: {_fmt_int(passed)}). "
        f"Effective block rate: {block_rate:.2f}%."
    ))
    add_table(
        doc, ["Metric", "Total"],
        [["Allowed Requests",  _fmt_int(allowed)],
         ["Blocked Requests",  _fmt_int(blocked)],
         ["Counted Requests",  _fmt_int(counted)],
         ["Passed Requests",   _fmt_int(passed)],
         ["Block Rate",        f"{block_rate:.2f}%"]],
        col_widths=[2.4, 2.0],
    )

    # ---- 3. Daily traffic trend (CloudWatch — full period) ----
    add_heading(doc, "Daily Traffic Trend", level=1)
    add_paragraph(doc, (
        "Daily Allowed and Blocked request counts derived from CloudWatch "
        "metrics for the full reporting period."
    ))
    insert_image(doc, chart_trend(
        "Daily Allowed vs Blocked Requests",
        daily_trend.get("AllowedRequests", []),
        daily_trend.get("BlockedRequests",  []),
    ))

    # ---- 4. Blocked requests by rule (CloudWatch — full period) ----
    add_heading(doc, "Blocked Requests by Rule", level=1)
    blocked_by_rule = sorted(
        [
            (rule, m.get("BlockedRequests", 0))
            for rule, m in cw_metrics.items()
            if rule != "ALL" and m.get("BlockedRequests", 0) > 0
        ],
        key=lambda x: x[1],
        reverse=True,
    )[:10]
    insert_image(doc, chart_bar(
        "Blocked Requests by Rule",
        blocked_by_rule,
        "Blocked Requests", PALETTE["danger"],
    ))
    if blocked_by_rule:
        top_rule, top_val = blocked_by_rule[0]
        add_paragraph(doc, (
            f"\"{top_rule}\" had the highest block count over the period: "
            f"{_fmt_int(top_val)} blocked request(s)."
        ))
    else:
        add_paragraph(doc, "No rules blocked traffic during this period.")

    # ---- 5. AWS WAF rule breakdown table ----
    add_heading(doc, "AWS WAF Rule Breakdown", level=1)
    add_paragraph(doc, (
        "Each row represents a top-level entry in the Web ACL: an inline "
        "rule, a customer rule group reference, or a managed rule group. "
        "Rule labels listed are those emitted by the rule(s)."
    ), italic=True)
    rb_rows = [[
        r["name"], r["type"], r["rule_count"],
        (r["description"][:140] + "...") if len(r["description"]) > 140
        else r["description"],
        ", ".join(r["labels"]) if r["labels"] else "—",
    ] for r in rule_breakdown]
    add_table(
        doc,
        ["Rule / Group", "Type", "# Rules", "Short Description", "Rule Labels"],
        rb_rows, col_widths=[1.4, 1.2, 0.6, 2.0, 1.4],
    )

    # ---- 6. Requests by metric table (CloudWatch — full period) ----
    add_heading(doc, "Requests by Metric", level=1)
    metric_rows: List[List[Any]] = []
    for rule_name, m in cw_metrics.items():
        metric_rows.append([
            rule_name,
            _fmt_int(m.get("AllowedRequests",  0)),
            _fmt_int(m.get("BlockedRequests",  0)),
            _fmt_int(m.get("CountedRequests",  0)),
            _fmt_int(m.get("PassedRequests",   0)),
        ])
    metric_rows.sort(
        key=lambda r: int(str(r[2]).replace(",", "")) if r[0] != "ALL" else -1,
        reverse=True,
    )
    add_table(
        doc,
        ["Rule", "Allowed", "Blocked", "Counted", "Passed"],
        metric_rows, col_widths=[1.6, 1.1, 1.1, 1.1, 1.1],
    )

    # ---- 7. Termination rules — totals (CloudWatch — full period) ----
    add_heading(doc, "Termination Rules — Totals", level=1)
    term_rows = [
        [rule_name, _fmt_int(m.get("BlockedRequests", 0))]
        for rule_name, m in cw_metrics.items()
        if rule_name != "ALL" and m.get("BlockedRequests", 0) > 0
    ]
    term_rows.sort(key=lambda r: int(r[1].replace(",", "")), reverse=True)
    if term_rows:
        add_table(doc, ["Rule", "Blocked Requests"],
                  term_rows, col_widths=[3.6, 1.6])
    else:
        add_paragraph(doc, "No rule blocked traffic during this period.")

    # ---- 8. Top countries (CloudWatch Logs — full period) ----
    add_heading(doc, "Top Countries by Request Volume", level=1)
    if has_logs:
        countries = weekly_breakdowns["countries"].most_common(10)
        insert_image(doc, chart_bar(
            "Top 10 Source Countries", countries,
            "Requests", PALETTE["secondary"],
        ))
        add_paragraph(doc, _summarize_top("country", countries, total_log))
        add_table(
            doc, ["Country", "Requests"],
            [[c or "Unknown", _fmt_int(v)] for c, v in countries],
            col_widths=[2.0, 2.0],
        )
    else:
        _no_logs_note(doc)

    # ---- 9. Top URI paths (CloudWatch Logs — full period) ----
    add_heading(doc, "Top URI Paths", level=1)
    if has_logs:
        uris = weekly_breakdowns["uris"].most_common(10)
        insert_image(doc, chart_bar(
            "Top URI Paths", uris,
            "Requests", PALETTE["accent"],
        ))
        add_paragraph(doc, _summarize_top("URI path", uris, total_log))
    else:
        _no_logs_note(doc)

    # ---- 10. Top HTTP methods (CloudWatch Logs — full period) ----
    add_heading(doc, "Top HTTP Methods", level=1)
    if has_logs:
        methods = weekly_breakdowns["methods"].most_common(10)
        insert_image(doc, chart_donut("HTTP Methods Distribution", methods))
        add_paragraph(doc, _summarize_top("HTTP method", methods, total_log))
    else:
        _no_logs_note(doc)

    # ---- 11. Top client IPs (CloudWatch Logs — full period) ----
    add_heading(doc, "Top Client IPs", level=1)
    if has_logs:
        ips = weekly_breakdowns["ips"].most_common(10)
        insert_image(doc, chart_bar(
            "Top Client IPs", ips,
            "Requests", PALETTE["highlight"],
        ))
        add_paragraph(doc, _summarize_top("client IP", ips, total_log))
        add_table(
            doc, ["Client IP", "Requests"],
            [[ip, _fmt_int(v)] for ip, v in ips],
            col_widths=[2.4, 2.0],
        )
    else:
        _no_logs_note(doc)

    # ---- 12. Requests terminated by rule (CloudWatch Logs — full period) ----
    add_heading(doc, "Requests Terminated by Rule", level=1)
    if has_logs:
        terminations = weekly_breakdowns["terminations_by_rule"].most_common(10)
        insert_image(doc, chart_bar(
            "Terminating Actions by Rule (BLOCK / CAPTCHA / CHALLENGE)",
            terminations, "Terminating events", PALETTE["danger"],
        ))
        if terminations:
            add_paragraph(doc, (
                f"\"{terminations[0][0]}\" issued the most terminating actions "
                f"over the period, with {_fmt_int(terminations[0][1])} event(s)."
            ))
        else:
            add_paragraph(doc, "No terminating actions recorded in the logs.")
    else:
        _no_logs_note(doc)

    _atomic_save(doc, output_path)
    _safe_print(f"Report written to {output_path}")


def _atomic_save(doc: Document, output_path: Path) -> None:
    """Write to a sibling tempfile then os.replace() to avoid partial writes."""
    parent = output_path.parent
    parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=".waf_report.", suffix=".docx.tmp", dir=str(parent))
    tmp_path = Path(tmp_name)
    try:
        os.close(fd)
        doc.save(str(tmp_path))
        os.replace(tmp_path, output_path)
    except Exception:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------
def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Generate a Weekly AWS WAF Word report (SSO).")
    p.add_argument("--profile",
                   help="AWS SSO profile name (configured in ~/.aws/config).")
    p.add_argument("--account-id", help="Expected AWS account ID (12 digits).")
    p.add_argument("--region",     help="AWS region (e.g. us-east-1).")
    p.add_argument("--scope", choices=sorted(SCOPE_VALUES), default="REGIONAL")
    p.add_argument("--web-acl",    help="Web ACL name (skips picker).")
    p.add_argument("--from-date", dest="from_date",
                   help="Reporting period start date (YYYY-MM-DD, UTC).")
    p.add_argument("--to-date",   dest="to_date",
                   help="Reporting period end date (YYYY-MM-DD, UTC, inclusive).")
    p.add_argument("--output", default="waf_report.docx",
                   help="Output Word document path (must end in .docx).")
    return p.parse_args()


def main() -> int:
    args = parse_args()

    profile = args.profile or _prompt(
        "AWS SSO profile",
        lambda v: _validate(v, PROFILE_RE, "profile name"))
    region = args.region or _prompt(
        "AWS region (e.g. us-east-1)",
        lambda v: _validate(v, REGION_RE, "region"))
    account_id: Optional[str] = args.account_id
    if account_id:
        account_id = _validate(account_id, ACCOUNT_RE, "account id")
    else:
        raw = input(
            "AWS account ID (12 digits, optional, blank to skip): ").strip()
        if raw:
            account_id = _validate(raw, ACCOUNT_RE, "account id")

    if args.web_acl is not None:
        args.web_acl = _validate(args.web_acl, WEB_ACL_NAME_RE, "web acl name")
    if args.scope not in SCOPE_VALUES:
        raise SystemExit(f"Invalid scope: {args.scope}")

    from_raw = args.from_date or _prompt(
        "Reporting start date (YYYY-MM-DD, UTC)",
        lambda v: _validate(v, DATE_RE, "from-date"))
    to_raw = args.to_date or _prompt(
        "Reporting end date (YYYY-MM-DD, UTC, inclusive)",
        lambda v: _validate(v, DATE_RE, "to-date"))
    period_start = _parse_report_date(from_raw, "from-date")
    period_end   = (_parse_report_date(to_raw, "to-date")
                    + timedelta(days=1, seconds=-1))
    if period_end <= period_start:
        raise SystemExit("--to-date must be on or after --from-date.")
    window_days = (period_end - period_start).days + 1
    if window_days > MAX_DAYS:
        raise SystemExit(
            f"Reporting window {window_days} days exceeds {MAX_DAYS}-day limit.")

    output_path = _safe_output_path(args.output)

    session  = make_session(profile, region)
    identity = verify_identity(session, account_id)

    print(f"Listing Web ACLs ({args.scope}) ...")
    acls     = list_web_acls(session, args.scope)
    selected = select_web_acl(acls, args.web_acl)
    _safe_print(f"Selected Web ACL: {selected['Name']} ({selected['Id']})")

    print("Loading Web ACL detail ...")
    web_acl = get_web_acl_detail(
        session, args.scope, selected["Name"], selected["Id"])

    print("Building rule breakdown ...")
    rule_breakdown = build_rule_breakdown(session, args.scope, web_acl)

    print(f"Reporting period (UTC): {period_start.isoformat()} "
          f"-> {period_end.isoformat()}")

    print("Fetching CloudWatch metrics ...")
    cw_metrics = fetch_cw_metrics(
        session, args.scope, web_acl, period_start, period_end, region)

    print("Fetching daily traffic trend ...")
    daily_trend = fetch_cw_daily_trend(
        session, args.scope, web_acl, period_start, period_end, region)

    print("Checking WAF logging configuration ...")
    log_group = discover_log_group(session, web_acl["ARN"])

    weekly_breakdowns: Optional[Dict[str, Any]] = None
    if log_group:
        print(f"WAF log group: {log_group}")
        print("Fetching full-period breakdowns from CloudWatch Logs Insights ...")
        weekly_breakdowns = fetch_weekly_breakdowns(
            session, log_group, period_start, period_end)
        if not weekly_breakdowns["has_data"]:
            _warn("No log data found in the log group for this reporting period.")
            weekly_breakdowns = None
    else:
        print("WAF logging not configured — breakdown sections will be omitted.")

    print("Rendering Word document ...")
    build_document(
        output_path,
        identity=identity, region=region, scope=args.scope,
        period_start=period_start, period_end=period_end,
        web_acl=web_acl, rule_breakdown=rule_breakdown,
        weekly_breakdowns=weekly_breakdowns,
        cw_metrics=cw_metrics,
        daily_trend=daily_trend,
    )
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\nInterrupted.")
        sys.exit(130)
