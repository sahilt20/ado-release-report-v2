#!/usr/bin/env python3
"""Azure DevOps release lifecycle report generator — v2.0 (enhanced).

Outputs:
- Excel workbook (Dashboard, Master_View, Overview_KPIs, Release_Summary,
  Stage_Details, Attempt_Details, WorkItem_Details)
- JSON normalized report
- CSV files (summary, stages, attempts, work items)
- Markdown executive summary
- Standalone HTML report
"""

from __future__ import annotations

import argparse
import base64
import csv
import datetime as dt
import json
import os
import random
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from collections import Counter, defaultdict
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

API_VERSION_DEFAULT = "7.1"

REASON_MAP = {
    0: "none",
    1: "manual",
    2: "continuousIntegration",
    4: "schedule",
    8: "pullRequest",
    16: "buildCompletion",
    32: "resourceTrigger",
    64: "triggered",
    128: "unknown128",
}

ACTIVE_ENV_STATUSES = {"inprogress", "queued", "pending", "scheduled", "notstarted"}

# SLA targets per stage name (minutes)
STAGE_SLA_TARGETS: Dict[str, int] = {
    "Dev": 45,
    "QA": 90,
    "Staging": 120,
    "UAT": 180,
    "Prod": 60,
    "Production": 60,
}
DEFAULT_STAGE_SLA = 90

# ── Headers ────────────────────────────────────────────────────────────────────

SUMMARY_HEADERS = [
    "release_id", "release_name", "release_url", "release_status",
    "definition_id", "definition_name", "release_definition_name",
    "ci_pipeline_names", "ci_build_ids", "ci_build_numbers",
    "ci_repo_names", "ci_branches", "ci_projects",
    "created_on", "created_by", "modified_on", "modified_by",
    "trigger_reason", "current_stage", "current_stage_status",
    "stages_total", "stages_succeeded", "stages_partiallysucceeded",
    "stages_failed", "stages_inprogress", "stages_notstarted",
    "stages_canceled", "stages_rejected", "stages_notdeployed", "stages_other",
    "artifacts_count", "work_items_count", "work_item_ids", "health_bucket",
    "failed_stage_names", "inprogress_stage_names",
    "first_stage_start_time", "last_stage_end_time",
    "lifecycle_duration_minutes", "total_stage_retries",
    # ── NEW v2 fields ──
    "queue_wait_minutes", "approval_hold_minutes",
    "sla_breach", "rollback_flag", "environment_count",
    "bugs_count", "user_stories_count", "tasks_count",
    "tags",
]

STAGE_HEADERS = [
    "release_id", "release_name", "stage_id", "stage_name", "rank",
    "stage_status", "current_operation", "trigger_reason",
    "queued_on", "started_on", "completed_on", "duration_minutes",
    "attempt_count", "retry_count", "latest_attempt_status",
    "pre_approvals", "post_approvals",
    # ── NEW v2 fields ──
    "sla_target_minutes", "sla_breach",
    "approval_hold_minutes", "queue_wait_minutes",
]

ATTEMPT_HEADERS = [
    "release_id", "release_name", "stage_id", "stage_name",
    "attempt", "attempt_status", "attempt_reason",
    "queued_on", "started_on", "completed_on",
    "duration_minutes", "deployment_job_count",
]

WORK_ITEM_HEADERS = [
    "release_id", "release_name", "work_item_id", "work_item_type",
    "state", "title", "assigned_to", "created_date", "changed_date",
    "sources", "url",
]

MASTER_HEADERS = [
    "release_id", "release_definition_name", "release_name", "release_url",
    "release_status", "health_bucket", "definition_id", "definition_name",
    "ci_pipeline_names", "ci_build_ids", "ci_build_numbers",
    "ci_repo_names", "ci_branches", "ci_projects",
    "trigger_reason", "created_on", "created_by",
    "current_stage", "current_stage_status",
    "failed_stage_names", "inprogress_stage_names",
    "work_items_count", "total_stage_retries", "lifecycle_duration_minutes",
    "queue_wait_minutes", "approval_hold_minutes",
    "sla_breach", "rollback_flag",
    "stage_name", "stage_status", "stage_rank",
    "stage_retry_count", "stage_attempt_count", "latest_attempt_status",
    "stage_duration_minutes", "stage_sla_target_minutes", "stage_sla_breach",
    "attempt_number", "attempt_status", "attempt_reason",
    "attempt_queued_on", "attempt_started_on", "attempt_completed_on",
    "attempt_duration_minutes", "deployment_job_count",
    "work_item_ids", "work_item_titles", "work_item_states", "work_item_count",
]

# ── Utilities ──────────────────────────────────────────────────────────────────

def iso_to_dt(value: Optional[str]) -> Optional[dt.datetime]:
    if not value:
        return None
    try:
        return dt.datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return None


def duration_minutes(start: Optional[str], end: Optional[str]) -> Optional[float]:
    s, e = iso_to_dt(start), iso_to_dt(end)
    if not s or not e:
        return None
    return round((e - s).total_seconds() / 60.0, 2)


def as_text(value: Any) -> str:
    return "" if value is None else str(value)


def display_name(identity: Optional[Dict[str, Any]]) -> str:
    if not identity:
        return ""
    return identity.get("displayName") or identity.get("uniqueName") or identity.get("id") or ""


def decode_reason(reason: Any) -> str:
    if reason is None:
        return ""
    if isinstance(reason, str):
        return reason
    if isinstance(reason, int):
        return REASON_MAP.get(reason, str(reason))
    return str(reason)


def approval_snapshot(approvals: Optional[List[Dict[str, Any]]]) -> str:
    if not approvals:
        return ""
    parts: List[str] = []
    for a in approvals:
        name = display_name(a.get("approver"))
        status = a.get("status") or "unknown"
        parts.append(f"{name}:{status}" if name else status)
    return " | ".join(parts)


def approval_hold_minutes_calc(approvals: Optional[List[Dict[str, Any]]]) -> float:
    """Sum minutes spent waiting for all approvals in a list."""
    if not approvals:
        return 0.0
    total = 0.0
    for a in approvals:
        mins = duration_minutes(a.get("createdOn"), a.get("modifiedOn"))
        if mins and mins > 0:
            total += mins
    return round(total, 2)


def mean_or_zero(values: Sequence[float]) -> float:
    if not values:
        return 0.0
    return round(sum(values) / len(values), 2)


def dt_to_iso(value: dt.datetime) -> str:
    return value.replace(microsecond=0).isoformat().replace("+00:00", "Z")


# ── Azure DevOps API Client ────────────────────────────────────────────────────

class AzureDevOpsClient:
    def __init__(self, organization: str, project: str, pat: str,
                 api_version: str, timeout: int = 60, http_retries: int = 3,
                 retry_backoff_seconds: float = 1.5):
        self.organization = organization
        self.project = project
        self.api_version = api_version
        self.timeout = timeout
        self.http_retries = max(0, http_retries)
        self.retry_backoff_seconds = max(0.1, retry_backoff_seconds)
        token = base64.b64encode(f":{pat}".encode()).decode("ascii")
        self.headers = {"Authorization": f"Basic {token}", "Content-Type": "application/json"}

    def _request(self, url: str, params: Optional[Dict[str, Any]] = None) -> Tuple[Any, Dict[str, str]]:
        query = ""
        if params:
            filtered = {k: v for k, v in params.items() if v is not None and v != ""}
            if filtered:
                query = "?" + urllib.parse.urlencode(filtered)
        full_url = url + query
        attempt = 0
        while True:
            req = urllib.request.Request(full_url, headers=self.headers, method="GET")
            try:
                with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                    data = resp.read()
                    payload = json.loads(data.decode("utf-8")) if data else {}
                    headers = {k.lower(): v for k, v in resp.headers.items()}
                    return payload, headers
            except urllib.error.HTTPError as exc:
                if attempt < self.http_retries and exc.code in {408, 409, 429, 500, 502, 503, 504}:
                    time.sleep(self.retry_backoff_seconds * (2 ** attempt))
                    attempt += 1
                    continue
                raise
            except urllib.error.URLError:
                if attempt < self.http_retries:
                    time.sleep(self.retry_backoff_seconds * (2 ** attempt))
                    attempt += 1
                    continue
                raise

    def _release_url(self, path: str = "") -> str:
        return f"https://vsrm.dev.azure.com/{self.organization}/{self.project}/_apis/release{path}"

    def _core_url(self, path: str = "") -> str:
        return f"https://dev.azure.com/{self.organization}/{self.project}/_apis{path}"

    def list_releases(self, top: int = 100, definition_id: Optional[int] = None,
                      min_created: Optional[str] = None, max_created: Optional[str] = None) -> List[Dict]:
        results: List[Dict] = []
        params: Dict[str, Any] = {
            "api-version": self.api_version,
            "$top": min(top, 100) if top > 0 else 100,
            "queryOrder": "descending",
            "$expand": "environments",
        }
        if definition_id:
            params["definitionId"] = definition_id
        if min_created:
            params["minCreatedTime"] = min_created
        if max_created:
            params["maxCreatedTime"] = max_created
        url = self._release_url("/releases")
        while True:
            payload, headers = self._request(url, params)
            items = payload.get("value", [])
            results.extend(items)
            if top > 0 and len(results) >= top:
                results = results[:top]
                break
            token = headers.get("x-ms-continuationtoken")
            if not token:
                break
            params["continuationToken"] = token
        return results

    def get_release(self, release_id: int) -> Dict:
        url = self._release_url(f"/releases/{release_id}")
        params = {
            "api-version": self.api_version,
            "$expand": "environments,artifacts,approvals,manualInterventions,variables,tags",
        }
        try:
            payload, _ = self._request(url, params)
            return payload
        except Exception:
            payload, _ = self._request(url, {"api-version": self.api_version})
            return payload

    def get_release_workitems(self, release_id: int) -> List[Dict]:
        try:
            url = self._release_url(f"/releases/{release_id}/workitems")
            payload, _ = self._request(url, {"api-version": self.api_version})
            return payload.get("value", [])
        except Exception:
            return []

    def get_build_workitems(self, build_id: int, project: Optional[str] = None) -> List[Dict]:
        try:
            proj = project or self.project
            url = f"https://dev.azure.com/{self.organization}/{proj}/_apis/build/builds/{build_id}/workitems"
            payload, _ = self._request(url, {"api-version": self.api_version})
            return payload.get("value", [])
        except Exception:
            return []

    def get_workitems_batch(self, ids: List[int], project: Optional[str] = None) -> List[Dict]:
        if not ids:
            return []
        proj = project or self.project
        fields = ",".join([
            "System.Id", "System.Title", "System.WorkItemType",
            "System.State", "System.AssignedTo",
            "System.CreatedDate", "System.ChangedDate",
        ])
        results: List[Dict] = []
        for i in range(0, len(ids), 200):
            chunk = ids[i:i + 200]
            url = f"https://dev.azure.com/{self.organization}/{proj}/_apis/wit/workitems"
            params = {"ids": ",".join(str(x) for x in chunk), "fields": fields, "api-version": self.api_version}
            try:
                payload, _ = self._request(url, params)
                results.extend(payload.get("value", []))
            except Exception:
                pass
        return results


# ── Dummy Data Client ──────────────────────────────────────────────────────────

class DummyDataClient:
    """Generates realistic synthetic ADO release data for demo/testing."""

    DEFINITIONS = [
        {"id": 11, "name": "Payments Service Release"},
        {"id": 12, "name": "Core Platform Release"},
        {"id": 13, "name": "Mobile API Release"},
        {"id": 14, "name": "Data Pipeline Release"},
        {"id": 15, "name": "Identity & Auth Release"},
    ]
    STAGES = ["Dev", "QA", "Staging", "UAT", "Prod"]
    CREATORS = [
        "Alice Chen", "Bob Martinez", "Carol Singh",
        "David Kim", "Emma Thompson", "Frank Okonkwo",
        "Grace Liu", "Henry Patel",
    ]
    APPROVERS = [
        "James Wilson", "Sarah Johnson", "Mike Davis",
        "Lisa Brown", "Tom Anderson",
    ]
    REPOS = ["payments-service", "core-platform", "mobile-api", "data-pipeline", "auth-service"]
    BRANCHES = ["main", "release/2.4", "release/3.0", "hotfix/critical", "release/2.5"]
    PIPELINES = ["CI-Payments", "CI-CorePlatform", "CI-MobileAPI", "CI-DataPipeline", "CI-Auth"]
    WI_TYPES = ["User Story", "Bug", "Task", "Feature", "Bug", "User Story"]
    WI_STATES = ["Active", "Resolved", "Closed", "Active", "Resolved", "Closed", "New"]
    WI_TITLES = [
        "Add OAuth2 PKCE flow", "Fix null pointer in payment processor",
        "Refactor token refresh logic", "Improve API response time",
        "Handle edge case in retry logic", "Update dependency to v3.2.1",
        "Add unit tests for auth module", "Fix race condition in cache layer",
        "Implement rate limiting", "Add audit trail for admin actions",
        "Fix XSS vulnerability in dashboard", "Optimize database query",
        "Add support for multi-region", "Implement graceful degradation",
        "Fix memory leak in stream processor", "Add metrics endpoint",
        "Upgrade TLS to 1.3", "Add dark mode support",
        "Fix intermittent timeout in batch job", "Improve error messages",
    ]
    TAGS_POOL = ["hotfix", "scheduled", "regression", "security-patch", "rollback", "milestone"]
    TRIGGER_REASONS = ["manual", "continuousIntegration", "schedule", "pullRequest", "buildCompletion"]

    def __init__(self, seed: int = 42, count: int = 30):
        self.rng = random.Random(seed)
        self.count = count
        self._data: Optional[Dict] = None

    def _mk_identity(self, name: str) -> Dict:
        safe = name.lower().replace(" ", ".")
        return {"displayName": name, "uniqueName": f"{safe}@contoso.com", "id": f"uid-{safe}"}

    def _mk_approval(self, approver_name: str, status: str,
                     base_time: dt.datetime, hold_mins: float) -> Dict:
        created = dt_to_iso(base_time)
        modified = dt_to_iso(base_time + dt.timedelta(minutes=hold_mins))
        return {
            "approver": self._mk_identity(approver_name),
            "status": status,
            "createdOn": created,
            "modifiedOn": modified,
            "comments": "" if status == "approved" else "Needs rework on UAT signoff",
        }

    def _build_deploy_step(self, attempt: int, status: str, start: dt.datetime,
                            duration_mins: float, jobs: int) -> Dict:
        end = start + dt.timedelta(minutes=duration_mins)
        reasons = ["automated", "manual", "redeployTrigger", "rollback"]
        return {
            "attempt": attempt,
            "status": status,
            "reason": self.rng.choice(reasons),
            "queuedOn": dt_to_iso(start - dt.timedelta(minutes=self.rng.uniform(1, 5))),
            "startedOn": dt_to_iso(start),
            "completedOn": dt_to_iso(end) if status not in ("inprogress", "queued") else None,
            "releaseDeployPhases": [{"deploymentJobs": [{}] * jobs}],
        }

    def _stage_payload(self, stage_name: str, rank: int, status: str,
                       base_time: dt.datetime, approver: str) -> Dict:
        sla = STAGE_SLA_TARGETS.get(stage_name, DEFAULT_STAGE_SLA)
        duration = self.rng.uniform(sla * 0.4, sla * 1.6)
        start = base_time + dt.timedelta(minutes=self.rng.uniform(2, 10))
        queued = base_time

        # Build deployment attempts
        deploys = []
        n_attempts = 1
        if status in ("failed", "partiallysucceeded") and self.rng.random() < 0.5:
            n_attempts = self.rng.randint(2, 3)
        for i in range(1, n_attempts + 1):
            a_status = "succeeded" if i == n_attempts and status == "succeeded" else (
                "failed" if i < n_attempts else status
            )
            deploys.append(self._build_deploy_step(i, a_status, start, duration / n_attempts,
                                                    self.rng.randint(2, 8)))

        # Approvals
        hold_mins = self.rng.uniform(5, 240) if self.rng.random() < 0.4 else 0.0
        pre_approval_status = "approved" if status not in ("rejected",) else "rejected"
        pre_approvals = [self._mk_approval(approver, pre_approval_status, queued, hold_mins)]
        post_approvals = []
        if status == "succeeded" and self.rng.random() < 0.5:
            hold2 = self.rng.uniform(2, 30)
            post_approvals = [self._mk_approval(
                self.rng.choice(self.APPROVERS), "approved",
                start + dt.timedelta(minutes=duration), hold2
            )]

        end_time = start + dt.timedelta(minutes=duration)
        return {
            "id": self.rng.randint(1000, 9999),
            "name": stage_name,
            "rank": rank,
            "status": status,
            "currentOperation": None,
            "triggerReason": self.rng.choice([1, 2, 2, 1]),
            "queuedOn": dt_to_iso(queued),
            "deploySteps": deploys,
            "preDeployApprovals": pre_approvals,
            "postDeployApprovals": post_approvals,
            "_started_on": dt_to_iso(start),
            "_completed_on": dt_to_iso(end_time) if status not in ("inprogress", "notstarted", "notdeployed") else None,
            "_hold_mins": hold_mins,
        }

    def _generate_release(self, release_id: int, defn: Dict,
                           base_time: dt.datetime) -> Tuple[Dict, List[Dict]]:
        creator = self.rng.choice(self.CREATORS)
        approver = self.rng.choice(self.APPROVERS)
        repo_idx = self.DEFINITIONS.index(defn) % len(self.REPOS)
        repo = self.REPOS[repo_idx]
        branch = self.rng.choice(self.BRANCHES)
        pipeline = self.PIPELINES[repo_idx]
        build_id = self.rng.randint(10000, 99999)
        build_num = f"20260{self.rng.randint(1,9)}.{self.rng.randint(1,30)}.{self.rng.randint(1,9)}"
        trigger = self.rng.choice(self.TRIGGER_REASONS)
        is_rollback = self.rng.random() < 0.08

        # Determine stage statuses (simulate realistic pipelines)
        r = self.rng.random()
        if r < 0.45:
            # Fully succeeded
            stage_statuses = ["succeeded"] * 5
            rel_status = "succeeded"
        elif r < 0.58:
            # Failed at QA
            stage_statuses = ["succeeded", "failed", "notdeployed", "notdeployed", "notdeployed"]
            rel_status = "active"
        elif r < 0.68:
            # Failed at UAT
            stage_statuses = ["succeeded", "succeeded", "succeeded", "rejected", "notdeployed"]
            rel_status = "active"
        elif r < 0.76:
            # In progress at Staging
            stage_statuses = ["succeeded", "succeeded", "inprogress", "notstarted", "notstarted"]
            rel_status = "active"
        elif r < 0.83:
            # In progress at Prod
            stage_statuses = ["succeeded", "succeeded", "succeeded", "succeeded", "inprogress"]
            rel_status = "active"
        elif r < 0.88:
            # Partially succeeded
            stage_statuses = ["succeeded", "partiallysucceeded", "succeeded", "succeeded", "succeeded"]
            rel_status = "succeeded"
        elif r < 0.93:
            # Abandoned
            stage_statuses = ["succeeded", "failed", "notdeployed", "notdeployed", "notdeployed"]
            rel_status = "abandoned"
        else:
            # Succeeded with retries at staging
            stage_statuses = ["succeeded", "succeeded", "succeeded", "succeeded", "succeeded"]
            rel_status = "succeeded"

        stages = []
        current_time = base_time + dt.timedelta(minutes=self.rng.uniform(5, 20))
        for i, (sname, sstatus) in enumerate(zip(self.STAGES, stage_statuses)):
            if sstatus == "notdeployed":
                stages.append({
                    "id": self.rng.randint(1000, 9999), "name": sname, "rank": i + 1,
                    "status": "notDeployed", "currentOperation": None, "triggerReason": 1,
                    "queuedOn": None, "deploySteps": [], "preDeployApprovals": [],
                    "postDeployApprovals": [], "_started_on": None, "_completed_on": None,
                    "_hold_mins": 0.0,
                })
                continue
            if sstatus == "notstarted":
                stages.append({
                    "id": self.rng.randint(1000, 9999), "name": sname, "rank": i + 1,
                    "status": "notStarted", "currentOperation": None, "triggerReason": 1,
                    "queuedOn": None, "deploySteps": [], "preDeployApprovals": [],
                    "postDeployApprovals": [], "_started_on": None, "_completed_on": None,
                    "_hold_mins": 0.0,
                })
                continue
            stage = self._stage_payload(sname, i + 1, sstatus, current_time, approver)
            stages.append(stage)
            sla = STAGE_SLA_TARGETS.get(sname, DEFAULT_STAGE_SLA)
            current_time += dt.timedelta(minutes=sla * 0.9 + self.rng.uniform(0, 30))

        # Work items
        n_wi = self.rng.randint(2, 7)
        wi_ids = [self.rng.randint(1000, 9999) for _ in range(n_wi)]
        wi_details = []
        wi_assignees = self.rng.choices(self.CREATORS, k=n_wi)
        for wid, assignee in zip(wi_ids, wi_assignees):
            wtype = self.rng.choice(self.WI_TYPES)
            wi_details.append({
                "id": wid,
                "fields": {
                    "System.Id": wid,
                    "System.Title": self.rng.choice(self.WI_TITLES),
                    "System.WorkItemType": wtype,
                    "System.State": self.rng.choice(self.WI_STATES),
                    "System.AssignedTo": {"displayName": assignee, "uniqueName": f"{assignee.lower().replace(' ','.')}@contoso.com"},
                    "System.CreatedDate": dt_to_iso(base_time - dt.timedelta(days=self.rng.randint(1, 30))),
                    "System.ChangedDate": dt_to_iso(base_time - dt.timedelta(hours=self.rng.randint(1, 48))),
                },
                "url": f"https://dev.azure.com/contoso/CorePlatform/_workitems/edit/{wid}",
            })

        tags = []
        if is_rollback:
            tags.append("rollback")
        if self.rng.random() < 0.15:
            tags.append(self.rng.choice([t for t in self.TAGS_POOL if t != "rollback"]))

        release = {
            "id": release_id,
            "name": f"{defn['name'].split()[0]}-{defn['name'].split()[1][:3].upper()}-{release_id:04d}",
            "status": rel_status,
            "createdOn": dt_to_iso(base_time),
            "createdBy": self._mk_identity(creator),
            "modifiedOn": dt_to_iso(current_time),
            "modifiedBy": self._mk_identity(creator),
            "releaseDefinition": {"id": defn["id"], "name": defn["name"]},
            "reason": self.rng.choice([1, 2, 2, 4, 8, 16]),
            "environments": stages,
            "tags": tags,
            "artifacts": [{
                "type": "Build",
                "alias": f"_{repo}",
                "definitionReference": {
                    "buildUri": {"id": str(build_id)},
                    "buildId": {"id": str(build_id)},
                    "version": {"name": build_num},
                    "definition": {"name": pipeline},
                    "repository": {"name": repo},
                    "branch": {"name": branch},
                    "project": {"name": "CorePlatform"},
                },
            }],
            "_work_items": wi_details,
            "_rollback": is_rollback,
        }
        return release, wi_details

    def _generate(self) -> Dict:
        releases = []
        work_items_by_release: Dict[int, List[Dict]] = {}
        base = dt.datetime(2026, 1, 1, 8, 0, tzinfo=dt.timezone.utc)
        for i in range(self.count):
            defn = self.rng.choice(self.DEFINITIONS)
            offset_days = self.rng.uniform(0, 62)
            offset_hours = self.rng.uniform(0, 23)
            base_time = base + dt.timedelta(days=offset_days, hours=offset_hours)
            rid = 5000 + i
            release, wi = self._generate_release(rid, defn, base_time)
            releases.append(release)
            work_items_by_release[rid] = wi
        self._data = {"releases": releases, "work_items": work_items_by_release}
        return self._data

    @property
    def data(self) -> Dict:
        if self._data is None:
            self._generate()
        return self._data

    def list_releases(self, top: int = 100, **_) -> List[Dict]:
        return self.data["releases"][:top] if top > 0 else self.data["releases"]

    def get_release(self, release_id: int) -> Dict:
        for r in self.data["releases"]:
            if r["id"] == release_id:
                return r
        return {}

    def get_release_workitems(self, release_id: int) -> List[Dict]:
        wi = self.data["work_items"].get(release_id, [])
        return [{"id": w["id"], "url": w["url"]} for w in wi]

    def get_build_workitems(self, build_id: int, project: Optional[str] = None) -> List[Dict]:
        return []

    def get_workitems_batch(self, ids: List[int], project: Optional[str] = None) -> List[Dict]:
        all_wi: List[Dict] = []
        for wi_list in self.data["work_items"].values():
            for wi in wi_list:
                if wi["id"] in ids:
                    all_wi.append(wi)
        return all_wi


# ── Report Builder ─────────────────────────────────────────────────────────────

class ReleaseReportBuilder:
    def __init__(self, client: Any, verbose: bool = False, include_raw: bool = False):
        self.client = client
        self.verbose = verbose
        self.include_raw = include_raw

    def _log(self, msg: str) -> None:
        if self.verbose:
            print(f"[{dt.datetime.utcnow().strftime('%H:%M:%S')}] {msg}", flush=True)

    def _extract_build_artifact_ids(self, release: Dict) -> List[Tuple[int, str]]:
        results: List[Tuple[int, str]] = []
        for art in release.get("artifacts", []):
            if art.get("type") != "Build":
                continue
            defref = art.get("definitionReference", {})
            bid_str = (defref.get("buildId") or defref.get("buildUri") or {}).get("id", "")
            proj = (defref.get("project") or {}).get("name", "")
            try:
                results.append((int(bid_str), proj))
            except (ValueError, TypeError):
                pass
        return results

    def _extract_ci_metadata(self, release: Dict) -> Dict[str, str]:
        pipelines, build_ids, build_nums, repos, branches, projects = [], [], [], [], [], []
        for art in release.get("artifacts", []):
            if art.get("type") != "Build":
                continue
            defref = art.get("definitionReference", {})
            pipelines.append((defref.get("definition") or {}).get("name", ""))
            bid = (defref.get("buildId") or defref.get("buildUri") or {}).get("id", "")
            build_ids.append(bid)
            build_nums.append((defref.get("version") or {}).get("name", ""))
            repos.append((defref.get("repository") or {}).get("name", ""))
            branches.append((defref.get("branch") or {}).get("name", ""))
            projects.append((defref.get("project") or {}).get("name", ""))
        join = lambda lst: "; ".join(x for x in lst if x)
        return {
            "ci_pipeline_names": join(pipelines),
            "ci_build_ids": join(build_ids),
            "ci_build_numbers": join(build_nums),
            "ci_repo_names": join(repos),
            "ci_branches": join(branches),
            "ci_projects": join(projects),
            "artifacts_count": len(release.get("artifacts", [])),
        }

    def _collect_workitems(self, release: Dict) -> Tuple[List[Dict], Dict[int, Dict]]:
        rid = release["id"]
        wi_refs: Dict[int, str] = {}
        for wi in self.client.get_release_workitems(rid):
            wid = wi.get("id")
            if wid:
                wi_refs[int(wid)] = "release"
        for build_id, proj in self._extract_build_artifact_ids(release):
            for wi in self.client.get_build_workitems(build_id, proj or None):
                wid = wi.get("id")
                if wid and int(wid) not in wi_refs:
                    wi_refs[int(wid)] = f"build:{build_id}"
        details_list = self.client.get_workitems_batch(list(wi_refs.keys()))
        details_map: Dict[int, Dict] = {int(w["id"]): w for w in details_list}
        rows: List[Dict] = []
        for wid, source in wi_refs.items():
            d = details_map.get(wid, {})
            f = d.get("fields", {})
            assigned = f.get("System.AssignedTo", "")
            rows.append({
                "work_item_id": wid,
                "work_item_type": f.get("System.WorkItemType", ""),
                "state": f.get("System.State", ""),
                "title": f.get("System.Title", ""),
                "assigned_to": display_name(assigned) if isinstance(assigned, dict) else as_text(assigned),
                "created_date": f.get("System.CreatedDate", ""),
                "changed_date": f.get("System.ChangedDate", ""),
                "sources": source,
                "url": d.get("url", ""),
            })
        return rows, details_map

    def _build_stage_rows(self, release: Dict) -> Tuple[
        List[Dict], List[Dict], Dict[str, Any]
    ]:
        stage_rows, attempt_rows = [], []
        counters: Dict[str, int] = defaultdict(int)
        first_start: Optional[str] = None
        last_end: Optional[str] = None
        current_stage = ""
        current_stage_status = ""
        failed_stages, inprogress_stages = [], []
        total_retries = 0
        total_approval_hold = 0.0

        for env in release.get("environments", []):
            raw_status = (env.get("status") or "").lower()
            norm_status = {
                "notdeployed": "notDeployed",
                "notstarted": "notStarted",
                "inprogress": "inProgress",
                "partiallysucceeded": "partiallySucceeded",
            }.get(raw_status, raw_status)
            counters[raw_status] += 1

            stage_name = env.get("name", "")
            stage_id = env.get("id", 0)

            if raw_status == "inprogress":
                current_stage = stage_name
                current_stage_status = "inProgress"
                inprogress_stages.append(stage_name)
            elif raw_status in ("failed", "rejected"):
                failed_stages.append(stage_name)

            deploys = env.get("deploySteps", [])
            attempt_count = len(deploys)
            retry_count = max(0, attempt_count - 1)
            total_retries += retry_count
            latest_attempt_status = deploys[-1].get("status", "") if deploys else ""

            # Attempt rows
            for dep in deploys:
                q_on = dep.get("queuedOn")
                s_on = dep.get("startedOn") or env.get("_started_on")
                c_on = dep.get("completedOn") or env.get("_completed_on")
                jobs = sum(
                    len(phase.get("deploymentJobs", []))
                    for phase in dep.get("releaseDeployPhases", [])
                )
                attempt_rows.append({
                    "release_id": release["id"],
                    "release_name": release.get("name", ""),
                    "stage_id": stage_id,
                    "stage_name": stage_name,
                    "attempt": dep.get("attempt", 1),
                    "attempt_status": dep.get("status", ""),
                    "attempt_reason": dep.get("reason", ""),
                    "queued_on": q_on,
                    "started_on": s_on,
                    "completed_on": c_on,
                    "duration_minutes": duration_minutes(s_on, c_on),
                    "deployment_job_count": jobs,
                })

            s_on = deploys[0].get("startedOn") if deploys else env.get("_started_on")
            c_on = deploys[-1].get("completedOn") if deploys else env.get("_completed_on")
            q_on = env.get("queuedOn")

            if s_on and (first_start is None or s_on < first_start):
                first_start = s_on
            if c_on and (last_end is None or c_on > last_end):
                last_end = c_on

            dur = duration_minutes(s_on, c_on)
            sla_target = STAGE_SLA_TARGETS.get(stage_name, DEFAULT_STAGE_SLA)
            sla_breach = bool(dur and dur > sla_target)

            pre_approvals = env.get("preDeployApprovals", [])
            post_approvals = env.get("postDeployApprovals", [])
            stage_hold = approval_hold_minutes_calc(pre_approvals) + approval_hold_minutes_calc(post_approvals)
            total_approval_hold += stage_hold

            queue_wait = duration_minutes(q_on, s_on) if q_on and s_on else None

            stage_rows.append({
                "release_id": release["id"],
                "release_name": release.get("name", ""),
                "stage_id": stage_id,
                "stage_name": stage_name,
                "rank": env.get("rank", 0),
                "stage_status": norm_status,
                "current_operation": as_text(env.get("currentOperation")),
                "trigger_reason": decode_reason(env.get("triggerReason")),
                "queued_on": q_on,
                "started_on": s_on,
                "completed_on": c_on,
                "duration_minutes": dur,
                "attempt_count": attempt_count,
                "retry_count": retry_count,
                "latest_attempt_status": latest_attempt_status,
                "pre_approvals": approval_snapshot(pre_approvals),
                "post_approvals": approval_snapshot(post_approvals),
                "sla_target_minutes": sla_target,
                "sla_breach": sla_breach,
                "approval_hold_minutes": stage_hold,
                "queue_wait_minutes": queue_wait,
            })

        if not current_stage and counters.get("inprogress", 0) == 0:
            for env in reversed(release.get("environments", [])):
                s = (env.get("status") or "").lower()
                if s not in ("notdeployed", "notstarted", "notDeployed", "notStarted"):
                    current_stage = env.get("name", "")
                    current_stage_status = s
                    break

        return stage_rows, attempt_rows, {
            "counters": counters,
            "first_start": first_start,
            "last_end": last_end,
            "current_stage": current_stage,
            "current_stage_status": current_stage_status,
            "failed_stages": failed_stages,
            "inprogress_stages": inprogress_stages,
            "total_retries": total_retries,
            "total_approval_hold": total_approval_hold,
        }

    def _release_health_bucket(self, release: Dict, stage_meta: Dict) -> str:
        status = (release.get("status") or "").lower()
        counters = stage_meta["counters"]
        if status in ("abandoned", "canceled"):
            return "blocked"
        if counters.get("failed", 0) > 0 or counters.get("rejected", 0) > 0:
            return "blocked"
        if counters.get("inprogress", 0) > 0:
            return "attention"
        if stage_meta["total_retries"] > 0 or counters.get("partiallysucceeded", 0) > 0:
            return "attention"
        return "healthy"

    def _build_overview(self, summaries: List[Dict], stage_rows: List[Dict]) -> Dict:
        total = len(summaries)
        if total == 0:
            return {}
        healthy = sum(1 for s in summaries if s.get("health_bucket") == "healthy")
        attention = sum(1 for s in summaries if s.get("health_bucket") == "attention")
        blocked = sum(1 for s in summaries if s.get("health_bucket") == "blocked")
        succeeded = sum(1 for s in summaries if s.get("release_status") == "succeeded")
        abandoned = sum(1 for s in summaries if s.get("release_status") == "abandoned")
        sla_breaches = sum(1 for s in summaries if s.get("sla_breach"))

        durations = [s["lifecycle_duration_minutes"] for s in summaries if s.get("lifecycle_duration_minutes")]
        retries_list = [s["total_stage_retries"] for s in summaries if s.get("total_stage_retries")]
        queue_waits = [s["queue_wait_minutes"] for s in summaries if s.get("queue_wait_minutes")]
        approval_holds = [s["approval_hold_minutes"] for s in summaries if s.get("approval_hold_minutes")]

        # DORA-adjacent metrics
        dates = []
        for s in summaries:
            d = iso_to_dt(s.get("created_on"))
            if d:
                dates.append(d.date())
        deploy_freq_per_day = round(total / max((max(dates) - min(dates)).days + 1, 1), 2) if dates else 0.0
        change_failure_rate = round(blocked / total * 100, 1) if total else 0.0
        mttr_minutes = mean_or_zero([s["lifecycle_duration_minutes"] for s in summaries
                                     if s.get("health_bucket") == "blocked" and s.get("lifecycle_duration_minutes")])

        # Top failed/retried stages
        failed_ctr: Counter = Counter()
        retried_ctr: Counter = Counter()
        for sr in stage_rows:
            if (sr.get("stage_status") or "").lower() in ("failed", "rejected"):
                failed_ctr[sr["stage_name"]] += 1
            if (sr.get("retry_count") or 0) > 0:
                retried_ctr[sr["stage_name"]] += sr["retry_count"]

        # Daily release trend
        daily: Counter = Counter()
        for d in dates:
            daily[str(d)] += 1

        # Per-definition summary
        by_def: Dict[str, Dict] = defaultdict(lambda: {"total": 0, "succeeded": 0, "blocked": 0, "retries": 0})
        for s in summaries:
            dname = s.get("release_definition_name", "Unknown")
            by_def[dname]["total"] += 1
            if s.get("release_status") == "succeeded":
                by_def[dname]["succeeded"] += 1
            if s.get("health_bucket") == "blocked":
                by_def[dname]["blocked"] += 1
            by_def[dname]["retries"] += s.get("total_stage_retries", 0)

        trigger_dist = Counter(s.get("trigger_reason", "unknown") for s in summaries)
        status_dist = Counter(s.get("release_status", "unknown") for s in summaries)

        return {
            "generated_on_utc": dt_to_iso(dt.datetime.now(dt.timezone.utc)),
            "total_releases": total,
            "success_rate_pct": round(succeeded / total * 100, 1),
            "blocked_rate_pct": round(blocked / total * 100, 1),
            "sla_breach_count": sla_breaches,
            "sla_breach_rate_pct": round(sla_breaches / total * 100, 1),
            "avg_lifecycle_minutes": mean_or_zero(durations),
            "avg_retries_per_release": mean_or_zero(retries_list),
            "avg_queue_wait_minutes": mean_or_zero(queue_waits),
            "avg_approval_hold_minutes": mean_or_zero(approval_holds),
            "in_progress_releases": sum(1 for s in summaries if s.get("current_stage_status") == "inProgress"),
            "health_healthy": healthy,
            "health_attention": attention,
            "health_blocked": blocked,
            "rollback_count": sum(1 for s in summaries if s.get("rollback_flag")),
            # DORA
            "dora_deploy_frequency_per_day": deploy_freq_per_day,
            "dora_change_failure_rate_pct": change_failure_rate,
            "dora_mttr_minutes": mttr_minutes,
            "dora_lead_time_proxy_minutes": mean_or_zero(queue_waits),
            # distributions
            "status_distribution": dict(status_dist),
            "trigger_distribution": dict(trigger_dist),
            "top_5_failed_stages": dict(failed_ctr.most_common(5)),
            "top_5_retried_stages": dict(retried_ctr.most_common(5)),
            "daily_release_trend": dict(sorted(daily.items())),
            "per_definition_summary": dict(by_def),
        }

    def build_report(self, top: int = 100, definition_id: Optional[int] = None,
                     min_created: Optional[str] = None, max_created: Optional[str] = None) -> Dict:
        self._log("Fetching release list…")
        releases = self.client.list_releases(top=top, definition_id=definition_id,
                                              min_created=min_created, max_created=max_created)
        self._log(f"Processing {len(releases)} releases…")

        all_summaries, all_stages, all_attempts, all_workitems = [], [], [], []
        raw_releases = []

        for i, rel_stub in enumerate(releases, 1):
            rid = rel_stub["id"]
            self._log(f"  [{i}/{len(releases)}] Release {rid}")
            release = self.client.get_release(rid)
            if self.include_raw:
                raw_releases.append(release)

            ci_meta = self._extract_ci_metadata(release)
            stage_rows, attempt_rows, stage_meta = self._build_stage_rows(release)
            wi_rows, _ = self._collect_workitems(release)

            all_stages.extend(stage_rows)
            all_attempts.extend(attempt_rows)

            for wi in wi_rows:
                all_workitems.append({"release_id": rid, "release_name": release.get("name", ""), **wi})

            counters = stage_meta["counters"]
            lc_dur = duration_minutes(stage_meta["first_start"], stage_meta["last_end"])

            created_on = release.get("createdOn", "")
            queue_wait = duration_minutes(created_on, stage_meta["first_start"])

            wi_types = Counter(w.get("work_item_type", "") for w in wi_rows)
            tags = release.get("tags", [])
            if isinstance(tags, dict):
                tags = list(tags.keys())
            is_rollback = release.get("_rollback", False) or "rollback" in [t.lower() for t in tags]
            sla_breach = any(sr.get("sla_breach") for sr in stage_rows)

            health = self._release_health_bucket(release, stage_meta)

            summary = {
                "release_id": rid,
                "release_name": release.get("name", ""),
                "release_url": release.get("url", f"https://dev.azure.com/contoso/_releaseManagement/index?releaseId={rid}"),
                "release_status": (release.get("status") or "").lower(),
                "definition_id": (release.get("releaseDefinition") or {}).get("id", ""),
                "definition_name": (release.get("releaseDefinition") or {}).get("name", ""),
                "release_definition_name": (release.get("releaseDefinition") or {}).get("name", ""),
                **ci_meta,
                "created_on": created_on,
                "created_by": display_name(release.get("createdBy")),
                "modified_on": release.get("modifiedOn", ""),
                "modified_by": display_name(release.get("modifiedBy")),
                "trigger_reason": decode_reason(release.get("reason")),
                "current_stage": stage_meta["current_stage"],
                "current_stage_status": stage_meta["current_stage_status"],
                "stages_total": len(release.get("environments", [])),
                "stages_succeeded": counters.get("succeeded", 0),
                "stages_partiallysucceeded": counters.get("partiallysucceeded", 0),
                "stages_failed": counters.get("failed", 0),
                "stages_inprogress": counters.get("inprogress", 0),
                "stages_notstarted": counters.get("notstarted", 0),
                "stages_canceled": counters.get("canceled", 0),
                "stages_rejected": counters.get("rejected", 0),
                "stages_notdeployed": counters.get("notdeployed", 0),
                "stages_other": sum(v for k, v in counters.items()
                                    if k not in {"succeeded", "partiallysucceeded", "failed",
                                                 "inprogress", "notstarted", "canceled",
                                                 "rejected", "notdeployed"}),
                "artifacts_count": ci_meta["artifacts_count"],
                "work_items_count": len(wi_rows),
                "work_item_ids": "; ".join(str(w["work_item_id"]) for w in wi_rows),
                "health_bucket": health,
                "failed_stage_names": "; ".join(stage_meta["failed_stages"]),
                "inprogress_stage_names": "; ".join(stage_meta["inprogress_stages"]),
                "first_stage_start_time": stage_meta["first_start"],
                "last_stage_end_time": stage_meta["last_end"],
                "lifecycle_duration_minutes": lc_dur,
                "total_stage_retries": stage_meta["total_retries"],
                "queue_wait_minutes": queue_wait,
                "approval_hold_minutes": stage_meta["total_approval_hold"],
                "sla_breach": sla_breach,
                "rollback_flag": is_rollback,
                "environment_count": len(release.get("environments", [])),
                "bugs_count": wi_types.get("Bug", 0),
                "user_stories_count": wi_types.get("User Story", 0),
                "tasks_count": wi_types.get("Task", 0),
                "tags": "; ".join(tags) if tags else "",
            }
            all_summaries.append(summary)

        overview = self._build_overview(all_summaries, all_stages)
        report = {
            "overview": overview,
            "summary": all_summaries,
            "stages": all_stages,
            "attempts": all_attempts,
            "work_items": all_workitems,
        }
        if self.include_raw:
            report["raw_releases"] = raw_releases
        return report


# ── Output Writers ─────────────────────────────────────────────────────────────

def write_json(report: Dict, path: str) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2, default=str)


def write_csv(rows: List[Dict], headers: List[str], path: str) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def build_master_rows(report: Dict) -> List[Dict]:
    summaries_by_id = {s["release_id"]: s for s in report["summary"]}
    stages_by_rid: Dict[int, List[Dict]] = defaultdict(list)
    for sr in report["stages"]:
        stages_by_rid[sr["release_id"]].append(sr)
    attempts_by_stage: Dict[Tuple[int, int], List[Dict]] = defaultdict(list)
    for ar in report["attempts"]:
        attempts_by_stage[(ar["release_id"], ar["stage_id"])].append(ar)
    wi_by_rid: Dict[int, List[Dict]] = defaultdict(list)
    for wi in report["work_items"]:
        wi_by_rid[wi["release_id"]].append(wi)

    master: List[Dict] = []
    for rid, summary in summaries_by_id.items():
        wi_list = wi_by_rid.get(rid, [])
        wi_ids_str = "; ".join(str(w["work_item_id"]) for w in wi_list)
        wi_titles_str = "; ".join(w.get("title", "") for w in wi_list)
        wi_states_str = "; ".join(w.get("state", "") for w in wi_list)

        for sr in stages_by_rid.get(rid, []):
            attempts = attempts_by_stage.get((rid, sr["stage_id"]), [])
            if not attempts:
                row = {**summary, **{
                    "stage_name": sr["stage_name"],
                    "stage_status": sr["stage_status"],
                    "stage_rank": sr["rank"],
                    "stage_retry_count": sr["retry_count"],
                    "stage_attempt_count": sr["attempt_count"],
                    "latest_attempt_status": sr["latest_attempt_status"],
                    "stage_duration_minutes": sr["duration_minutes"],
                    "stage_sla_target_minutes": sr["sla_target_minutes"],
                    "stage_sla_breach": sr["sla_breach"],
                    "attempt_number": None, "attempt_status": None, "attempt_reason": None,
                    "attempt_queued_on": None, "attempt_started_on": None,
                    "attempt_completed_on": None, "attempt_duration_minutes": None,
                    "deployment_job_count": None,
                    "work_item_ids": wi_ids_str, "work_item_titles": wi_titles_str,
                    "work_item_states": wi_states_str, "work_item_count": len(wi_list),
                }}
                master.append(row)
            else:
                for ar in attempts:
                    row = {**summary, **{
                        "stage_name": sr["stage_name"],
                        "stage_status": sr["stage_status"],
                        "stage_rank": sr["rank"],
                        "stage_retry_count": sr["retry_count"],
                        "stage_attempt_count": sr["attempt_count"],
                        "latest_attempt_status": sr["latest_attempt_status"],
                        "stage_duration_minutes": sr["duration_minutes"],
                        "stage_sla_target_minutes": sr["sla_target_minutes"],
                        "stage_sla_breach": sr["sla_breach"],
                        "attempt_number": ar["attempt"],
                        "attempt_status": ar["attempt_status"],
                        "attempt_reason": ar["attempt_reason"],
                        "attempt_queued_on": ar["queued_on"],
                        "attempt_started_on": ar["started_on"],
                        "attempt_completed_on": ar["completed_on"],
                        "attempt_duration_minutes": ar["duration_minutes"],
                        "deployment_job_count": ar["deployment_job_count"],
                        "work_item_ids": wi_ids_str,
                        "work_item_titles": wi_titles_str,
                        "work_item_states": wi_states_str,
                        "work_item_count": len(wi_list),
                    }}
                    master.append(row)
    return master


def build_overview_rows(overview: Dict) -> List[Tuple[str, str]]:
    rows = []
    scalar_keys = [
        "generated_on_utc", "total_releases", "success_rate_pct", "blocked_rate_pct",
        "sla_breach_count", "sla_breach_rate_pct", "avg_lifecycle_minutes",
        "avg_retries_per_release", "avg_queue_wait_minutes", "avg_approval_hold_minutes",
        "in_progress_releases", "health_healthy", "health_attention", "health_blocked",
        "rollback_count",
        "dora_deploy_frequency_per_day", "dora_change_failure_rate_pct",
        "dora_mttr_minutes", "dora_lead_time_proxy_minutes",
    ]
    for k in scalar_keys:
        if k in overview:
            rows.append((k, str(overview[k])))
    rows.append(("--- status distribution ---", ""))
    for k, v in (overview.get("status_distribution") or {}).items():
        rows.append((f"  status:{k}", str(v)))
    rows.append(("--- trigger distribution ---", ""))
    for k, v in (overview.get("trigger_distribution") or {}).items():
        rows.append((f"  trigger:{k}", str(v)))
    rows.append(("--- top failed stages ---", ""))
    for k, v in (overview.get("top_5_failed_stages") or {}).items():
        rows.append((f"  stage:{k}", str(v)))
    rows.append(("--- top retried stages ---", ""))
    for k, v in (overview.get("top_5_retried_stages") or {}).items():
        rows.append((f"  stage:{k}", str(v)))
    return rows


# ── Excel Writer ───────────────────────────────────────────────────────────────

def write_excel(report: Dict, path: str) -> None:
    try:
        import xlsxwriter
    except ImportError:
        write_excel_fallback(report, path)
        return

    wb = xlsxwriter.Workbook(path, {"strings_to_urls": False})

    # ── Formats ──
    hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1F3864", "font_color": "#FFFFFF",
                              "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    hdr_green = wb.add_format({"bold": True, "bg_color": "#1E5631", "font_color": "#FFFFFF",
                                "border": 1, "align": "center", "valign": "vcenter"})
    cell_fmt = wb.add_format({"border": 1, "valign": "vcenter"})
    num_fmt = wb.add_format({"border": 1, "num_format": "#,##0.00", "valign": "vcenter"})
    int_fmt = wb.add_format({"border": 1, "num_format": "#,##0", "valign": "vcenter"})
    pct_fmt = wb.add_format({"border": 1, "num_format": "0.0%", "valign": "vcenter"})

    healthy_fmt = wb.add_format({"bg_color": "#C6EFCE", "font_color": "#276221", "border": 1})
    attention_fmt = wb.add_format({"bg_color": "#FFEB9C", "font_color": "#9C6500", "border": 1})
    blocked_fmt = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006", "border": 1})
    success_fmt = wb.add_format({"bg_color": "#C6EFCE", "font_color": "#276221", "border": 1})
    fail_fmt = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006", "border": 1})
    warn_fmt = wb.add_format({"bg_color": "#FFEB9C", "font_color": "#9C6500", "border": 1})

    kpi_title_fmt = wb.add_format({"bold": True, "font_size": 14, "bg_color": "#1F3864",
                                   "font_color": "#FFFFFF", "border": 1, "align": "center"})
    kpi_val_fmt = wb.add_format({"bold": True, "font_size": 18, "bg_color": "#2E75B6",
                                 "font_color": "#FFFFFF", "border": 1, "align": "center"})
    kpi_label_fmt = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#D6E4F0",
                                   "border": 1, "align": "center"})
    section_fmt = wb.add_format({"bold": True, "font_size": 12, "bg_color": "#2E4057",
                                 "font_color": "#FFFFFF", "border": 1})
    dora_val_fmt = wb.add_format({"bold": True, "font_size": 14, "bg_color": "#1E5631",
                                  "font_color": "#FFFFFF", "border": 1, "align": "center"})
    dora_label_fmt = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#C8E6C9",
                                    "border": 1, "align": "center"})
    link_fmt = wb.add_format({"border": 1, "font_color": "#1155CC", "underline": True})

    overview = report.get("overview", {})
    summaries = report.get("summary", [])

    # ══════════════════════════════════════════════════════════
    # Sheet 1: Dashboard
    # ══════════════════════════════════════════════════════════
    dash = wb.add_worksheet("Dashboard")
    dash.set_zoom(90)
    dash.hide_gridlines(2)

    # Title banner
    dash.merge_range("A1:L1", "Azure DevOps Release Report — Executive Dashboard", kpi_title_fmt)
    dash.set_row(0, 30)
    dash.merge_range("A2:L2", f"Generated: {overview.get('generated_on_utc', '')}  |  Releases: {overview.get('total_releases', 0)}", kpi_label_fmt)
    dash.set_row(1, 18)

    # KPI Cards row (row 4–6, cols A-L, 4 cards of 3 cols each)
    dash.merge_range("A4:C4", "Total Releases", kpi_label_fmt)
    dash.merge_range("D4:F4", "Success Rate", kpi_label_fmt)
    dash.merge_range("G4:I4", "Blocked Rate", kpi_label_fmt)
    dash.merge_range("J4:L4", "Avg Duration (min)", kpi_label_fmt)
    dash.set_row(3, 18)

    dash.merge_range("A5:C5", overview.get("total_releases", 0), kpi_val_fmt)
    dash.merge_range("D5:F5", f"{overview.get('success_rate_pct', 0)}%", kpi_val_fmt)
    dash.merge_range("G5:I5", f"{overview.get('blocked_rate_pct', 0)}%", kpi_val_fmt)
    dash.merge_range("J5:L5", overview.get("avg_lifecycle_minutes", 0), kpi_val_fmt)
    dash.set_row(4, 40)

    # Health breakdown row (row 7–9)
    dash.merge_range("A7:D7", "Health Breakdown", section_fmt)
    dash.set_row(6, 20)
    dash.merge_range("A8:B8", "Healthy", hdr_green)
    dash.merge_range("C8:D8", overview.get("health_healthy", 0), healthy_fmt)
    dash.merge_range("A9:B9", "Attention", wb.add_format({"bold": True, "bg_color": "#9C6500", "font_color": "#FFF", "border": 1}))
    dash.merge_range("C9:D9", overview.get("health_attention", 0), attention_fmt)
    dash.merge_range("A10:B10", "Blocked", wb.add_format({"bold": True, "bg_color": "#9C0006", "font_color": "#FFF", "border": 1}))
    dash.merge_range("C10:D10", overview.get("health_blocked", 0), blocked_fmt)
    dash.merge_range("A11:B11", "SLA Breaches", hdr_fmt)
    dash.merge_range("C11:D11", overview.get("sla_breach_count", 0), warn_fmt)
    dash.merge_range("A12:B12", "Rollbacks", hdr_fmt)
    dash.merge_range("C12:D12", overview.get("rollback_count", 0), warn_fmt)

    # DORA Metrics (row 7–12, cols F-L)
    dash.merge_range("F7:L7", "DORA Metrics", section_fmt)
    dash.merge_range("F8:H8", "Deploy Frequency/Day", dora_label_fmt)
    dash.merge_range("I8:K8", "Change Failure Rate", dora_label_fmt)
    dash.merge_range("F9:H9", overview.get("dora_deploy_frequency_per_day", 0), dora_val_fmt)
    dash.merge_range("I9:K9", f"{overview.get('dora_change_failure_rate_pct', 0)}%", dora_val_fmt)
    dash.merge_range("F10:H10", "MTTR (min)", dora_label_fmt)
    dash.merge_range("I10:K10", "Avg Approval Hold (min)", dora_label_fmt)
    dash.merge_range("F11:H11", overview.get("dora_mttr_minutes", 0), dora_val_fmt)
    dash.merge_range("I11:K11", overview.get("avg_approval_hold_minutes", 0), dora_val_fmt)
    dash.merge_range("F12:H12", "Avg Queue Wait (min)", dora_label_fmt)
    dash.merge_range("I12:K12", overview.get("avg_retries_per_release", 0), dora_label_fmt)
    dash.merge_range("F13:H13", overview.get("avg_queue_wait_minutes", 0), dora_val_fmt)
    dash.merge_range("I13:K13", overview.get("avg_retries_per_release", 0), dora_val_fmt)

    # Top Failed Stages table
    dash.merge_range("A14:D14", "Top Failed Stages", section_fmt)
    dash.set_row(13, 20)
    dash.write("A15", "Stage Name", hdr_fmt)
    dash.write("B15", "Failure Count", hdr_fmt)
    for i, (sname, cnt) in enumerate(list((overview.get("top_5_failed_stages") or {}).items())[:5]):
        dash.write(15 + i, 0, sname, fail_fmt)
        dash.write(15 + i, 1, cnt, fail_fmt)

    # Top Retried Stages table
    dash.merge_range("F14:I14", "Top Retried Stages", section_fmt)
    dash.write("F15", "Stage Name", hdr_fmt)
    dash.write("G15", "Total Retries", hdr_fmt)
    for i, (sname, cnt) in enumerate(list((overview.get("top_5_retried_stages") or {}).items())[:5]):
        dash.write(15 + i, 5, sname, warn_fmt)
        dash.write(15 + i, 6, cnt, warn_fmt)

    # Per-definition summary table
    row_start = 22
    dash.merge_range(row_start, 0, row_start, 5, "Per-Definition Summary", section_fmt)
    dash.set_row(row_start, 20)
    for ci, col in enumerate(["Definition", "Total", "Succeeded", "Blocked", "Retries", "Success%"]):
        dash.write(row_start + 1, ci, col, hdr_fmt)
    for ri, (dname, d) in enumerate(list((overview.get("per_definition_summary") or {}).items())):
        r = row_start + 2 + ri
        success_pct = round(d["succeeded"] / d["total"] * 100, 1) if d["total"] else 0
        dash.write(r, 0, dname, cell_fmt)
        dash.write(r, 1, d["total"], int_fmt)
        dash.write(r, 2, d["succeeded"], success_fmt)
        dash.write(r, 3, d["blocked"], blocked_fmt if d["blocked"] > 0 else cell_fmt)
        dash.write(r, 4, d["retries"], warn_fmt if d["retries"] > 0 else cell_fmt)
        dash.write(r, 5, f"{success_pct}%", success_fmt if success_pct >= 80 else warn_fmt)

    # Release daily trend
    trend_row = row_start + 2 + len(overview.get("per_definition_summary") or {}) + 2
    dash.merge_range(trend_row, 0, trend_row, 5, "Release Trend (by Day)", section_fmt)
    dash.write(trend_row + 1, 0, "Date", hdr_fmt)
    dash.write(trend_row + 1, 1, "Releases", hdr_fmt)
    for ti, (dstr, cnt) in enumerate(list((overview.get("daily_release_trend") or {}).items())):
        dash.write(trend_row + 2 + ti, 0, dstr, cell_fmt)
        dash.write(trend_row + 2 + ti, 1, cnt, int_fmt)

    # Set column widths
    dash.set_column("A:A", 28)
    dash.set_column("B:L", 16)

    # ══════════════════════════════════════════════════════════
    # Sheet 2: Master_View
    # ══════════════════════════════════════════════════════════
    master_rows = build_master_rows(report)
    ms = wb.add_worksheet("Master_View")
    ms.freeze_panes(1, 0)
    ms.autofilter(0, 0, len(master_rows), len(MASTER_HEADERS) - 1)

    for ci, h in enumerate(MASTER_HEADERS):
        ms.write(0, ci, h, hdr_fmt)

    health_idx = MASTER_HEADERS.index("health_bucket") if "health_bucket" in MASTER_HEADERS else -1
    status_idx = MASTER_HEADERS.index("release_status") if "release_status" in MASTER_HEADERS else -1
    url_idx = MASTER_HEADERS.index("release_url") if "release_url" in MASTER_HEADERS else -1
    sla_idx = MASTER_HEADERS.index("stage_sla_breach") if "stage_sla_breach" in MASTER_HEADERS else -1

    col_widths = [max(len(h), 10) for h in MASTER_HEADERS]
    for ri, row in enumerate(master_rows, 1):
        health = row.get("health_bucket", "")
        for ci, h in enumerate(MASTER_HEADERS):
            val = row.get(h)
            display = as_text(val)
            if ci == url_idx and val:
                ms.write_url(ri, ci, val, link_fmt, display)
                col_widths[ci] = max(col_widths[ci], min(len(display), 50))
                continue
            if ci == health_idx:
                fmt = healthy_fmt if health == "healthy" else (attention_fmt if health == "attention" else blocked_fmt)
            elif ci == status_idx:
                s = (val or "").lower()
                fmt = success_fmt if s == "succeeded" else (fail_fmt if s in ("failed", "abandoned") else warn_fmt)
            elif ci == sla_idx:
                fmt = fail_fmt if val else success_fmt
            else:
                fmt = num_fmt if isinstance(val, float) else (int_fmt if isinstance(val, int) else cell_fmt)
            ms.write(ri, ci, val if val is not None else "", fmt)
            col_widths[ci] = max(col_widths[ci], min(len(display), 50))

    for ci, w in enumerate(col_widths):
        ms.set_column(ci, ci, max(w, 10))

    # ══════════════════════════════════════════════════════════
    # Sheet 3: Overview_KPIs
    # ══════════════════════════════════════════════════════════
    ov = wb.add_worksheet("Overview_KPIs")
    ov.set_column("A:A", 38)
    ov.set_column("B:B", 22)
    ov.write(0, 0, "Metric", hdr_fmt)
    ov.write(0, 1, "Value", hdr_fmt)
    for ri, (metric, value) in enumerate(build_overview_rows(overview), 1):
        ov.write(ri, 0, metric, cell_fmt if not metric.startswith("---") else section_fmt)
        ov.write(ri, 1, value, cell_fmt)

    # ══════════════════════════════════════════════════════════
    # Sheet 4: Release_Summary
    # ══════════════════════════════════════════════════════════
    rs = wb.add_worksheet("Release_Summary")
    rs.freeze_panes(1, 0)
    rs.autofilter(0, 0, len(summaries), len(SUMMARY_HEADERS) - 1)
    for ci, h in enumerate(SUMMARY_HEADERS):
        rs.write(0, ci, h, hdr_fmt)
    h_idx = SUMMARY_HEADERS.index("health_bucket") if "health_bucket" in SUMMARY_HEADERS else -1
    url_idx2 = SUMMARY_HEADERS.index("release_url") if "release_url" in SUMMARY_HEADERS else -1
    sla_idx2 = SUMMARY_HEADERS.index("sla_breach") if "sla_breach" in SUMMARY_HEADERS else -1
    col_widths2 = [max(len(h), 10) for h in SUMMARY_HEADERS]
    for ri, row in enumerate(summaries, 1):
        health = row.get("health_bucket", "")
        for ci, h in enumerate(SUMMARY_HEADERS):
            val = row.get(h)
            display = as_text(val)
            if ci == url_idx2 and val:
                rs.write_url(ri, ci, val, link_fmt, display)
                continue
            if ci == h_idx:
                fmt = healthy_fmt if health == "healthy" else (attention_fmt if health == "attention" else blocked_fmt)
            elif ci == sla_idx2:
                fmt = fail_fmt if val else success_fmt
            else:
                fmt = num_fmt if isinstance(val, float) else (int_fmt if isinstance(val, int) else cell_fmt)
            rs.write(ri, ci, val if val is not None else "", fmt)
            col_widths2[ci] = max(col_widths2[ci], min(len(display), 50))
    for ci, w in enumerate(col_widths2):
        rs.set_column(ci, ci, max(w, 10))

    # ══════════════════════════════════════════════════════════
    # Sheet 5: Stage_Details
    # ══════════════════════════════════════════════════════════
    stage_rows_all = report.get("stages", [])
    sd = wb.add_worksheet("Stage_Details")
    sd.freeze_panes(1, 0)
    sd.autofilter(0, 0, len(stage_rows_all), len(STAGE_HEADERS) - 1)
    for ci, h in enumerate(STAGE_HEADERS):
        sd.write(0, ci, h, hdr_fmt)
    sla_ci = STAGE_HEADERS.index("sla_breach") if "sla_breach" in STAGE_HEADERS else -1
    status_ci = STAGE_HEADERS.index("stage_status") if "stage_status" in STAGE_HEADERS else -1
    col_ws = [max(len(h), 10) for h in STAGE_HEADERS]
    for ri, row in enumerate(stage_rows_all, 1):
        for ci, h in enumerate(STAGE_HEADERS):
            val = row.get(h)
            display = as_text(val)
            if ci == sla_ci:
                fmt = fail_fmt if val else success_fmt
            elif ci == status_ci:
                s = (val or "").lower()
                fmt = success_fmt if "succeeded" in s else (fail_fmt if s in ("failed", "rejected") else (warn_fmt if "inprogress" in s or "partial" in s else cell_fmt))
            else:
                fmt = num_fmt if isinstance(val, float) else (int_fmt if isinstance(val, int) else cell_fmt)
            sd.write(ri, ci, val if val is not None else "", fmt)
            col_ws[ci] = max(col_ws[ci], min(len(display), 50))
    for ci, w in enumerate(col_ws):
        sd.set_column(ci, ci, max(w, 10))

    # ══════════════════════════════════════════════════════════
    # Sheet 6: Attempt_Details
    # ══════════════════════════════════════════════════════════
    attempt_rows_all = report.get("attempts", [])
    ad = wb.add_worksheet("Attempt_Details")
    ad.freeze_panes(1, 0)
    ad.autofilter(0, 0, len(attempt_rows_all), len(ATTEMPT_HEADERS) - 1)
    for ci, h in enumerate(ATTEMPT_HEADERS):
        ad.write(0, ci, h, hdr_fmt)
    a_status_ci = ATTEMPT_HEADERS.index("attempt_status") if "attempt_status" in ATTEMPT_HEADERS else -1
    col_wa = [max(len(h), 10) for h in ATTEMPT_HEADERS]
    for ri, row in enumerate(attempt_rows_all, 1):
        for ci, h in enumerate(ATTEMPT_HEADERS):
            val = row.get(h)
            display = as_text(val)
            if ci == a_status_ci:
                s = (val or "").lower()
                fmt = success_fmt if s == "succeeded" else (fail_fmt if s == "failed" else warn_fmt)
            else:
                fmt = num_fmt if isinstance(val, float) else (int_fmt if isinstance(val, int) else cell_fmt)
            ad.write(ri, ci, val if val is not None else "", fmt)
            col_wa[ci] = max(col_wa[ci], min(len(display), 50))
    for ci, w in enumerate(col_wa):
        ad.set_column(ci, ci, max(w, 10))

    # ══════════════════════════════════════════════════════════
    # Sheet 7: WorkItem_Details
    # ══════════════════════════════════════════════════════════
    wi_rows_all = report.get("work_items", [])
    wd = wb.add_worksheet("WorkItem_Details")
    wd.freeze_panes(1, 0)
    wd.autofilter(0, 0, len(wi_rows_all), len(WORK_ITEM_HEADERS) - 1)
    for ci, h in enumerate(WORK_ITEM_HEADERS):
        wd.write(0, ci, h, hdr_fmt)
    wi_url_ci = WORK_ITEM_HEADERS.index("url") if "url" in WORK_ITEM_HEADERS else -1
    wi_state_ci = WORK_ITEM_HEADERS.index("state") if "state" in WORK_ITEM_HEADERS else -1
    col_ww = [max(len(h), 10) for h in WORK_ITEM_HEADERS]
    for ri, row in enumerate(wi_rows_all, 1):
        for ci, h in enumerate(WORK_ITEM_HEADERS):
            val = row.get(h)
            display = as_text(val)
            if ci == wi_url_ci and val:
                wd.write_url(ri, ci, val, link_fmt, display)
                continue
            if ci == wi_state_ci:
                s = (val or "").lower()
                fmt = success_fmt if s in ("resolved", "closed") else (warn_fmt if s == "active" else cell_fmt)
            else:
                fmt = int_fmt if isinstance(val, int) else cell_fmt
            wd.write(ri, ci, val if val is not None else "", fmt)
            col_ww[ci] = max(col_ww[ci], min(len(display), 50))
    for ci, w in enumerate(col_ww):
        wd.set_column(ci, ci, max(w, 10))

    wb.close()


def write_excel_fallback(report: Dict, path: str) -> None:
    """Minimal XLSX fallback using raw XML (no xlsxwriter)."""
    sheets = {
        "Overview_KPIs": [["Metric", "Value"]] + [[m, v] for m, v in build_overview_rows(report.get("overview", {}))],
        "Release_Summary": [SUMMARY_HEADERS] + [[as_text(r.get(h)) for h in SUMMARY_HEADERS] for r in report.get("summary", [])],
        "Stage_Details": [STAGE_HEADERS] + [[as_text(r.get(h)) for h in STAGE_HEADERS] for r in report.get("stages", [])],
        "Attempt_Details": [ATTEMPT_HEADERS] + [[as_text(r.get(h)) for h in ATTEMPT_HEADERS] for r in report.get("attempts", [])],
        "WorkItem_Details": [WORK_ITEM_HEADERS] + [[as_text(r.get(h)) for h in WORK_ITEM_HEADERS] for r in report.get("work_items", [])],
    }

    def mk_sheet_xml(rows: List[List[str]]) -> str:
        xml = ['<?xml version="1.0" encoding="UTF-8"?>',
               '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>']
        for row in rows:
            xml.append("<row>")
            for cell in row:
                escaped = xml_escape(as_text(cell))
                xml.append(f'<c t="inlineStr"><is><t>{escaped}</t></is></c>')
            xml.append("</row>")
        xml.append("</sheetData></worksheet>")
        return "".join(xml)

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            + "".join(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                      for i in range(len(sheets)))
            + "</Types>")
        zf.writestr("_rels/.rels",
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>")
        sheet_names = list(sheets.keys())
        wb_rels = '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        wb_xml = '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        for i, name in enumerate(sheet_names):
            wb_xml += f'<sheet name="{xml_escape(name)}" sheetId="{i+1}" r:id="rId{i+1}"/>'
            wb_rels += f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>'
        wb_xml += "</sheets></workbook>"
        wb_rels += "</Relationships>"
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        for i, (name, rows) in enumerate(sheets.items()):
            zf.writestr(f"xl/worksheets/sheet{i+1}.xml", mk_sheet_xml(rows))


# ── HTML Report ────────────────────────────────────────────────────────────────

def write_html_report(report: Dict, path: str) -> None:
    overview = report.get("overview", {})
    summaries = report.get("summary", [])

    healthy_c = overview.get("health_healthy", 0)
    attention_c = overview.get("health_attention", 0)
    blocked_c = overview.get("health_blocked", 0)
    total = overview.get("total_releases", 0)

    # Build top-10 at-risk table
    at_risk = [s for s in summaries if s.get("health_bucket") in ("blocked", "attention")]
    at_risk.sort(key=lambda s: (0 if s["health_bucket"] == "blocked" else 1, s.get("release_name", "")))

    def health_badge(h: str) -> str:
        colors = {"healthy": ("#C6EFCE", "#276221"), "attention": ("#FFEB9C", "#9C6500"), "blocked": ("#FFC7CE", "#9C0006")}
        bg, fg = colors.get(h, ("#eee", "#333"))
        return f'<span style="background:{bg};color:{fg};padding:2px 8px;border-radius:4px;font-weight:bold;font-size:12px">{h.upper()}</span>'

    rows_html = ""
    for s in at_risk[:15]:
        h = s.get("health_bucket", "")
        rows_html += f"""<tr>
          <td><a href="{s.get('release_url','#')}" target="_blank" style="color:#1155CC">{s.get('release_name','')}</a></td>
          <td>{s.get('release_definition_name','')}</td>
          <td>{health_badge(h)}</td>
          <td>{s.get('current_stage','')}</td>
          <td>{s.get('failed_stage_names','')}</td>
          <td>{s.get('total_stage_retries',0)}</td>
          <td>{'YES' if s.get('sla_breach') else 'NO'}</td>
          <td>{s.get('lifecycle_duration_minutes','')}</td>
        </tr>"""

    def_rows = ""
    for dname, d in (overview.get("per_definition_summary") or {}).items():
        sp = round(d["succeeded"] / d["total"] * 100, 1) if d["total"] else 0
        bar_color = "#27AE60" if sp >= 80 else ("#F39C12" if sp >= 50 else "#E74C3C")
        def_rows += f"""<tr>
          <td style="font-weight:bold">{dname}</td>
          <td>{d['total']}</td>
          <td style="color:#27AE60;font-weight:bold">{d['succeeded']}</td>
          <td style="color:#E74C3C;font-weight:bold">{d['blocked']}</td>
          <td>{d['retries']}</td>
          <td>
            <div style="background:#eee;border-radius:4px;height:16px;width:100px;display:inline-block;vertical-align:middle">
              <div style="background:{bar_color};width:{sp}%;height:100%;border-radius:4px"></div>
            </div> {sp}%
          </td>
        </tr>"""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>ADO Release Report</title>
<style>
  *{{box-sizing:border-box;margin:0;padding:0}}
  body{{font-family:'Segoe UI',system-ui,sans-serif;background:#0D1117;color:#C9D1D9;line-height:1.5}}
  .header{{background:linear-gradient(135deg,#1F3864,#2E75B6);padding:24px 32px;border-bottom:2px solid #2E75B6}}
  .header h1{{font-size:24px;font-weight:700;color:#fff}}
  .header p{{color:#A0C4E8;font-size:13px;margin-top:4px}}
  .container{{max-width:1400px;margin:0 auto;padding:24px 32px}}
  .kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:16px;margin-bottom:24px}}
  .kpi-card{{background:#161B22;border:1px solid #30363D;border-radius:8px;padding:16px;text-align:center}}
  .kpi-card .val{{font-size:28px;font-weight:700;color:#58A6FF}}
  .kpi-card .lbl{{font-size:12px;color:#8B949E;margin-top:4px;text-transform:uppercase;letter-spacing:.5px}}
  .dora-grid{{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:24px}}
  .dora-card{{background:#0F2A1A;border:1px solid #1E5631;border-radius:8px;padding:16px;text-align:center}}
  .dora-card .val{{font-size:22px;font-weight:700;color:#3FB950}}
  .dora-card .lbl{{font-size:11px;color:#7EE787;margin-top:4px;text-transform:uppercase}}
  .health-bar{{display:flex;height:32px;border-radius:8px;overflow:hidden;margin-bottom:24px}}
  .h-healthy{{background:#238636;display:flex;align-items:center;justify-content:center;color:#fff;font-size:12px;font-weight:bold}}
  .h-attention{{background:#9E6A03;display:flex;align-items:center;justify-content:center;color:#fff;font-size:12px;font-weight:bold}}
  .h-blocked{{background:#DA3633;display:flex;align-items:center;justify-content:center;color:#fff;font-size:12px;font-weight:bold}}
  .section{{background:#161B22;border:1px solid #30363D;border-radius:8px;margin-bottom:24px;overflow:hidden}}
  .section-header{{background:#1F2937;padding:12px 16px;font-size:14px;font-weight:700;color:#F0F6FC;border-bottom:1px solid #30363D}}
  table{{width:100%;border-collapse:collapse;font-size:13px}}
  th{{background:#1F2937;color:#8B949E;font-weight:600;text-align:left;padding:8px 12px;border-bottom:1px solid #30363D;font-size:11px;text-transform:uppercase}}
  td{{padding:8px 12px;border-bottom:1px solid #21262D;color:#C9D1D9}}
  tr:hover td{{background:#1C2128}}
  .badge-healthy{{background:#1A3A1A;color:#3FB950;padding:2px 8px;border-radius:4px;font-size:11px;font-weight:bold}}
  .badge-attention{{background:#3A2A00;color:#E3B341;padding:2px 8px;border-radius:4px;font-size:11px;font-weight:bold}}
  .badge-blocked{{background:#3A0C0C;color:#F85149;padding:2px 8px;border-radius:4px;font-size:11px;font-weight:bold}}
  .footer{{text-align:center;padding:24px;color:#484F58;font-size:12px}}
</style>
</head>
<body>
<div class="header">
  <h1>Azure DevOps Release Report</h1>
  <p>Generated: {overview.get('generated_on_utc','')} &nbsp;|&nbsp; Total Releases: {total}</p>
</div>
<div class="container">

  <!-- KPI Grid -->
  <div class="kpi-grid">
    <div class="kpi-card"><div class="val">{total}</div><div class="lbl">Total Releases</div></div>
    <div class="kpi-card"><div class="val" style="color:#3FB950">{overview.get('success_rate_pct',0)}%</div><div class="lbl">Success Rate</div></div>
    <div class="kpi-card"><div class="val" style="color:#F85149">{overview.get('blocked_rate_pct',0)}%</div><div class="lbl">Blocked Rate</div></div>
    <div class="kpi-card"><div class="val">{overview.get('avg_lifecycle_minutes',0)}</div><div class="lbl">Avg Duration (min)</div></div>
    <div class="kpi-card"><div class="val" style="color:#E3B341">{overview.get('sla_breach_count',0)}</div><div class="lbl">SLA Breaches</div></div>
    <div class="kpi-card"><div class="val">{overview.get('rollback_count',0)}</div><div class="lbl">Rollbacks</div></div>
    <div class="kpi-card"><div class="val">{overview.get('in_progress_releases',0)}</div><div class="lbl">In Progress</div></div>
    <div class="kpi-card"><div class="val">{overview.get('avg_retries_per_release',0)}</div><div class="lbl">Avg Retries</div></div>
  </div>

  <!-- DORA Metrics -->
  <div class="section">
    <div class="section-header">DORA Metrics</div>
    <div style="padding:16px"><div class="dora-grid">
      <div class="dora-card"><div class="val">{overview.get('dora_deploy_frequency_per_day',0)}</div><div class="lbl">Deploys / Day</div></div>
      <div class="dora-card"><div class="val" style="color:{'#3FB950' if overview.get('dora_change_failure_rate_pct',0)<15 else '#F85149'}">{overview.get('dora_change_failure_rate_pct',0)}%</div><div class="lbl">Change Failure Rate</div></div>
      <div class="dora-card"><div class="val">{overview.get('dora_mttr_minutes',0)}</div><div class="lbl">MTTR (min)</div></div>
      <div class="dora-card"><div class="val">{overview.get('avg_queue_wait_minutes',0)}</div><div class="lbl">Lead Time Proxy (min)</div></div>
    </div></div>
  </div>

  <!-- Health Bar -->
  <div class="health-bar">
    <div class="h-healthy" style="width:{round(healthy_c/total*100,1) if total else 0}%">Healthy {healthy_c}</div>
    <div class="h-attention" style="width:{round(attention_c/total*100,1) if total else 0}%">Attention {attention_c}</div>
    <div class="h-blocked" style="width:{round(blocked_c/total*100,1) if total else 0}%">Blocked {blocked_c}</div>
  </div>

  <!-- Per-Definition Summary -->
  <div class="section">
    <div class="section-header">Per-Definition Summary</div>
    <table>
      <tr><th>Definition</th><th>Total</th><th>Succeeded</th><th>Blocked</th><th>Retries</th><th>Success Rate</th></tr>
      {def_rows}
    </table>
  </div>

  <!-- At-Risk Releases -->
  <div class="section">
    <div class="section-header">At-Risk Releases (Blocked / Attention)</div>
    <table>
      <tr><th>Release</th><th>Definition</th><th>Health</th><th>Current Stage</th><th>Failed Stages</th><th>Retries</th><th>SLA Breach</th><th>Duration (min)</th></tr>
      {rows_html if rows_html else '<tr><td colspan="8" style="text-align:center;color:#3FB950;padding:24px">All releases are healthy!</td></tr>'}
    </table>
  </div>

</div>
<div class="footer">ADO Release Report v2.0 — Generated by ado_release_report.py</div>
</body>
</html>"""

    with open(path, "w", encoding="utf-8") as f:
        f.write(html)


# ── Markdown Summary ───────────────────────────────────────────────────────────

def write_markdown_summary(report: Dict, path: str) -> None:
    overview = report.get("overview", {})
    summaries = report.get("summary", [])

    lines = [
        "# Release Executive Summary\n",
        f"**Generated:** {overview.get('generated_on_utc', 'N/A')}  \n",
        f"**Total Releases:** `{overview.get('total_releases', 0)}`  \n",
        f"**Success Rate:** `{overview.get('success_rate_pct', 0)}%`  \n",
        f"**Blocked Rate:** `{overview.get('blocked_rate_pct', 0)}%`  \n",
        f"**SLA Breaches:** `{overview.get('sla_breach_count', 0)}` ({overview.get('sla_breach_rate_pct', 0)}%)  \n",
        f"**Avg Duration:** `{overview.get('avg_lifecycle_minutes', 0)} min`  \n",
        f"**Avg Retries:** `{overview.get('avg_retries_per_release', 0)}`  \n",
        f"**Rollbacks:** `{overview.get('rollback_count', 0)}`  \n",
        "\n## DORA Metrics\n",
        f"| Metric | Value |\n|---|---|\n",
        f"| Deploy Frequency/Day | `{overview.get('dora_deploy_frequency_per_day', 0)}` |\n",
        f"| Change Failure Rate | `{overview.get('dora_change_failure_rate_pct', 0)}%` |\n",
        f"| MTTR (min) | `{overview.get('dora_mttr_minutes', 0)}` |\n",
        f"| Lead Time Proxy (min) | `{overview.get('avg_queue_wait_minutes', 0)}` |\n",
        "\n## Health Distribution\n",
        f"| Bucket | Count |\n|---|---|\n",
        f"| Healthy | `{overview.get('health_healthy', 0)}` |\n",
        f"| Attention | `{overview.get('health_attention', 0)}` |\n",
        f"| Blocked | `{overview.get('health_blocked', 0)}` |\n",
        "\n## Top Failed Stages\n",
    ]
    for stage, cnt in list((overview.get("top_5_failed_stages") or {}).items())[:5]:
        lines.append(f"- **{stage}**: {cnt} failures\n")
    lines.append("\n## Top Retried Stages\n")
    for stage, cnt in list((overview.get("top_5_retried_stages") or {}).items())[:5]:
        lines.append(f"- **{stage}**: {cnt} retries\n")
    lines.append("\n## Per-Definition Summary\n")
    lines.append("| Definition | Total | Succeeded | Blocked | Retries |\n|---|---|---|---|---|\n")
    for dname, d in (overview.get("per_definition_summary") or {}).items():
        lines.append(f"| {dname} | {d['total']} | {d['succeeded']} | {d['blocked']} | {d['retries']} |\n")
    lines.append("\n## At-Risk Releases\n")
    lines.append("| Release | Health | Stage | Failed Stages | Retries | SLA Breach |\n|---|---|---|---|---|---|\n")
    at_risk = sorted(
        [s for s in summaries if s.get("health_bucket") in ("blocked", "attention")],
        key=lambda s: (0 if s["health_bucket"] == "blocked" else 1),
    )
    for s in at_risk[:15]:
        lines.append(
            f"| {s.get('release_name', '')} | **{s.get('health_bucket', '').upper()}** | "
            f"{s.get('current_stage', '')} | {s.get('failed_stage_names', '')} | "
            f"{s.get('total_stage_retries', 0)} | {'YES' if s.get('sla_breach') else 'NO'} |\n"
        )

    with open(path, "w", encoding="utf-8") as f:
        f.writelines(lines)


# ── CLI ────────────────────────────────────────────────────────────────────────

def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Azure DevOps release lifecycle reporter v2.0",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    p.add_argument("--organization", "-o", default="", help="Azure DevOps org name")
    p.add_argument("--project", "-p", default="", help="Azure DevOps project name")
    p.add_argument("--pat", default="", help="Personal Access Token (or set ADO_PAT env var)")
    p.add_argument("--timeout", type=int, default=60)
    p.add_argument("--http-retries", type=int, default=3)
    p.add_argument("--definition-id", type=int, default=None)
    p.add_argument("--top", type=int, default=100)
    p.add_argument("--min-created-time", default=None)
    p.add_argument("--max-created-time", default=None)
    p.add_argument("--api-version", default=API_VERSION_DEFAULT)
    p.add_argument("--output-dir", default="output")
    p.add_argument("--file-prefix", default="ado_release_report")
    p.add_argument("--include-raw", action="store_true")
    p.add_argument("--dummy-data", action="store_true", help="Use synthetic data (no API)")
    p.add_argument("--dummy-count", type=int, default=30)
    p.add_argument("--dummy-seed", type=int, default=42)
    p.add_argument("--excel-only", action="store_true")
    p.add_argument("--verbose", action="store_true")
    return p.parse_args(argv)


def validate_args(args: argparse.Namespace) -> None:
    if args.dummy_data:
        return
    if not args.organization:
        print("ERROR: --organization is required", file=sys.stderr)
        sys.exit(1)
    if not args.project:
        print("ERROR: --project is required", file=sys.stderr)
        sys.exit(1)
    if not args.pat:
        args.pat = os.environ.get("ADO_PAT", "")
    if not args.pat:
        print("ERROR: --pat or ADO_PAT env var is required", file=sys.stderr)
        sys.exit(1)


def main(argv: Optional[List[str]] = None) -> None:
    args = parse_args(argv)
    validate_args(args)

    os.makedirs(args.output_dir, exist_ok=True)
    prefix = os.path.join(args.output_dir, args.file_prefix)

    if args.dummy_data:
        client: Any = DummyDataClient(seed=args.dummy_seed, count=args.dummy_count)
        print(f"[dummy] Generating {args.dummy_count} synthetic releases (seed={args.dummy_seed})")
    else:
        client = AzureDevOpsClient(
            args.organization, args.project, args.pat,
            args.api_version, args.timeout, args.http_retries,
        )

    builder = ReleaseReportBuilder(client, verbose=args.verbose, include_raw=args.include_raw)
    report = builder.build_report(
        top=args.top,
        definition_id=args.definition_id,
        min_created=args.min_created_time,
        max_created=args.max_created_time,
    )

    excel_path = f"{prefix}.xlsx"
    print(f"Writing Excel → {excel_path}")
    write_excel(report, excel_path)

    if not args.excel_only:
        json_path = f"{prefix}.json"
        print(f"Writing JSON  → {json_path}")
        write_json(report, json_path)

        print(f"Writing CSVs  → {prefix}_*.csv")
        write_csv(report["summary"], SUMMARY_HEADERS, f"{prefix}_summary.csv")
        write_csv(report["stages"], STAGE_HEADERS, f"{prefix}_stages.csv")
        write_csv(report["attempts"], ATTEMPT_HEADERS, f"{prefix}_attempts.csv")
        write_csv(report["work_items"], WORK_ITEM_HEADERS, f"{prefix}_workitems.csv")
        write_csv(build_master_rows(report), MASTER_HEADERS, f"{prefix}_all_data.csv")

        md_path = f"{prefix}_summary.md"
        print(f"Writing MD    → {md_path}")
        write_markdown_summary(report, md_path)

        html_path = f"{prefix}_dashboard.html"
        print(f"Writing HTML  → {html_path}")
        write_html_report(report, html_path)

    ov = report.get("overview", {})
    print(f"\nReport complete:")
    print(f"  Releases  : {ov.get('total_releases', 0)}")
    print(f"  Healthy   : {ov.get('health_healthy', 0)}")
    print(f"  Attention : {ov.get('health_attention', 0)}")
    print(f"  Blocked   : {ov.get('health_blocked', 0)}")
    print(f"  Success % : {ov.get('success_rate_pct', 0)}%")
    print(f"  SLA Breach: {ov.get('sla_breach_count', 0)}")
    print(f"  DORA CFR  : {ov.get('dora_change_failure_rate_pct', 0)}%")
    print(f"  DORA MTTR : {ov.get('dora_mttr_minutes', 0)} min")


if __name__ == "__main__":
    main()
