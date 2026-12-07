#!/usr/bin/env python3
"""
Bitbucket Server - Project-Level Repository Inventory

Lists every repository in one or more Bitbucket Server projects (or in ALL projects)
and writes an Excel report with per-repo details plus a per-project summary.
No input spreadsheet is needed.

Requirements:  pip install requests openpyxl

Credentials (first match wins): command-line argument > environment variable > interactive prompt
    --bitbucket_url / BBS_URL
    --username      / BBS_USERNAME
    --password      / BBS_PASSWORD
    --token         / BBS_TOKEN      (HTTP access token; use instead of username/password)

Examples:
    # Windows PowerShell
    $env:BBS_URL="https://bitbucket.example.com"; $env:BBS_USERNAME="user"; $env:BBS_PASSWORD="pass"
    python inventory_bbs_project_repos.py                      # all projects
    python inventory_bbs_project_repos.py --projects ABC XYZ   # selected projects
    python inventory_bbs_project_repos.py --no-details         # fast: repo list only

    # Linux / macOS
    export BBS_URL=https://bitbucket.example.com BBS_USERNAME=user BBS_PASSWORD=pass
    python3 inventory_bbs_project_repos.py --projects ABC

Per-repo columns: project_key, project_name, repo_slug, repo_id, clone_url, is_empty,
default_branch, is_archived, visibility, is_fork, size (bytes/MB/GB), tip_size_mb, lfs_enabled,
number_of_branches, number_of_tags, number_of_commits (default branch),
number_of_prs (all states) and open PRs, last_commit_date (default branch only), last_commit_days,
large-file checks (see below), scanned_date, error.

Sizes: size_* comes from the Bitbucket "/sizes" web endpoint, which some servers/auth methods reject.
When that fails the size columns are left blank (never 0) and the reason, including the HTTP status,
is in the error column. tip_size_mb is a fallback: the total size of the files at the tip of the
default branch (no history), filled in by the large-file scan when it completes. number_of_commits is
counted by paging through the default-branch history, which can be slow on very large repositories.

Large-file check: the files at the tip of the default branch are walked through the REST
"browse" API. files_over_100mb counts files > 100 MB (this includes the > 400 MB files);
files_over_400mb counts files > 400 MB. Files already stored in Git LFS are tiny pointer
files and are not flagged; history is not scanned. large_file_scan is "complete",
"partial (limit reached)", "failed" or "skipped". Use --no-file-scan to skip this check
(it makes one request per directory), or --max-dir-requests to change the per-repo cap.
lfs_enabled needs repo-admin rights; if it cannot be determined it is blank and the
reason is in the error column.
"""

import argparse
import getpass
import logging
import os
import sys
import threading
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from urllib.parse import quote

import requests
from requests.adapters import HTTPAdapter
from urllib3.exceptions import InsecureRequestWarning
from urllib3.util.retry import Retry

PAGE_SIZE = 1000
TIMEOUT = (10, 60)  # connect, read (seconds)
MB = 1024 ** 2
LARGE_FILE_MB = 100   # GitHub blocks pushes of files larger than 100 MB
HUGE_FILE_MB = 400
MAX_LISTED_LARGE_FILES = 20

REPO_COLUMNS = [
    "project_key", "project_name", "repo_slug", "repo_id", "clone_url",
    "is_empty", "default_branch", "is_archived", "visibility", "is_fork",
    "size_in_bytes", "size_mb", "size_gb", "tip_size_mb", "lfs_enabled",
    "number_of_branches", "number_of_tags", "number_of_commits",
    "number_of_prs", "number_of_open_prs", "last_commit_date", "last_commit_days",
    "files_over_100mb", "files_over_400mb", "largest_file_mb", "largest_file_path",
    "large_files", "large_file_scan", "scanned_date", "error",
]
PROJECT_COLUMNS = [
    "project_key", "project_name", "description", "is_public", "number_of_repos",
    "total_size_gb", "total_tip_size_gb", "scanned_date",
]


def get_config_value(arg_value, env_var, prompt, secret=False, required=True):
    """Resolve a setting from CLI argument, environment variable, or interactive prompt."""
    if arg_value:
        return arg_value
    env_value = os.getenv(env_var)
    if env_value:
        print(f"Using {env_var} from environment variable")
        return env_value
    if not required:
        return None
    if not sys.stdin.isatty():
        sys.exit(f"ERROR: {env_var} is not set. Pass it as an argument or environment variable.")
    return getpass.getpass(prompt) if secret else input(prompt)


def build_session(args, username, password, token):
    session = requests.Session()
    retries = Retry(
        total=5, backoff_factor=1, status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"], raise_on_status=False,
    )
    session.mount("https://", HTTPAdapter(max_retries=retries, pool_maxsize=50))
    session.mount("http://", HTTPAdapter(max_retries=retries, pool_maxsize=50))
    if token:
        session.headers["Authorization"] = f"Bearer {token}"
    else:
        session.auth = (username, password)
    session.headers["Accept"] = "application/json"
    session.verify = args.ca_bundle if args.ca_bundle else not args.insecure
    return session


def api_get(session, url, **kwargs):
    return session.get(url, timeout=TIMEOUT, **kwargs)


def next_page_start(data, start):
    """Return the next page offset, guarding against a server that does not advance (infinite loop)."""
    following = data.get("nextPageStart")
    if not isinstance(following, int) or following <= start:
        raise RuntimeError(f"paging did not advance (start={start}, nextPageStart={following})")
    return following


def paged_values(session, url, params=None):
    """Yield every item from a paged Bitbucket REST endpoint."""
    start = 0
    while True:
        query = dict(params or {}, start=start, limit=PAGE_SIZE)
        response = api_get(session, url, params=query)
        response.raise_for_status()
        data = response.json()
        yield from data.get("values", [])
        if data.get("isLastPage", True):
            return
        start = next_page_start(data, start)


def count_paged(session, url, params=None):
    return sum(1 for _ in paged_values(session, url, params))


def fetch_repo_size(session, base_url, project_key, slug):
    """Repository size in bytes from the /sizes web endpoint; raises with the HTTP status if unusable."""
    response = api_get(session, f"{base_url}/projects/{project_key}/repos/{slug}/sizes", allow_redirects=False)
    if response.is_redirect:
        # Web (non-REST) endpoint: unaccepted credentials (e.g. HTTP access tokens) get sent to the login page
        raise RuntimeError(f"HTTP {response.status_code} redirect to '{response.headers.get('Location', '')}' "
                           "(credentials not accepted by this web endpoint; try username/password instead of a token)")
    if response.status_code != 200:
        raise RuntimeError(f"HTTP {response.status_code} (repo admin permission may be required)")
    try:
        data = response.json()
    except ValueError:
        # Typically an HTML login page or an empty body: this web endpoint can reject token/API-style auth
        raise RuntimeError(f"HTTP 200 but non-JSON response (content-type '{response.headers.get('Content-Type', '')}', "
                           f"{len(response.content)} bytes)") from None
    size = data.get("repository") if isinstance(data, dict) else None
    size = size.get("size") if isinstance(size, dict) else size
    if not isinstance(size, (int, float)) or size < 0:
        raise RuntimeError(f"unexpected response format: {str(data)[:100]}")
    return int(size)


def count_commits(session, api):
    """Count default-branch commits by paging (the 'totalCount' field is capped at limit+1, so it is not used)."""
    total = 0
    latest = None
    for commit in paged_values(session, f"{api}/commits"):
        if latest is None:
            latest = commit.get("committerTimestamp")
        total += 1
    return total, latest


def check_connection(session, base_url):
    """Fail fast with a clear message on bad URL, credentials, or TLS problems."""
    try:
        response = api_get(session, f"{base_url}/rest/api/1.0/projects", params={"limit": 1})
    except requests.exceptions.SSLError:
        sys.exit("ERROR: TLS certificate verification failed. Use --ca-bundle <file> "
                 "for an internal CA, or --insecure to skip verification.")
    except requests.exceptions.RequestException as exc:
        sys.exit(f"ERROR: Cannot reach {base_url}: {exc}")
    if response.status_code == 401:
        sys.exit("ERROR: Authentication failed (HTTP 401). Check username/password or token.")
    if response.status_code != 200:
        sys.exit(f"ERROR: Unexpected response from {base_url} (HTTP {response.status_code}). "
                 "Check the Bitbucket URL (include any context path, e.g. https://host/bitbucket).")


def get_projects(session, base_url, project_keys):
    if not project_keys:
        return list(paged_values(session, f"{base_url}/rest/api/1.0/projects"))
    projects = []
    for key in project_keys:
        response = api_get(session, f"{base_url}/rest/api/1.0/projects/{key}")
        if response.status_code == 200:
            projects.append(response.json())
        else:
            logging.error(f"Project '{key}' not accessible (HTTP {response.status_code}); skipping")
    return projects


def get_repos(session, base_url, project_key):
    return list(paged_values(session, f"{base_url}/rest/api/1.0/projects/{project_key}/repos"))


def scan_large_files(session, api, max_requests):
    """Walk the default branch tree via the browse API and report files over the size limits."""
    pending = [""]
    requests_made = 0
    complete = True
    large = []  # (size_bytes, path) for files > LARGE_FILE_MB
    largest = (0, "")
    total_bytes = 0
    while pending:
        directory = pending.pop()
        start = 0
        while True:
            if requests_made >= max_requests:
                return large, largest, False, total_bytes
            requests_made += 1
            url = f"{api}/browse/{quote(directory, safe='/')}" if directory else f"{api}/browse"
            response = api_get(session, url, params={"start": start, "limit": PAGE_SIZE})
            response.raise_for_status()
            children = response.json().get("children", {})
            for child in children.get("values", []):
                name = child["path"]["toString"]
                full = name if not directory or name.startswith(directory + "/") else f"{directory}/{name}"
                if child.get("type") == "DIRECTORY":
                    pending.append(full)
                else:
                    size = child.get("size") or 0
                    total_bytes += size
                    if size > largest[0]:
                        largest = (size, full)
                    if size > LARGE_FILE_MB * MB:
                        large.append((size, full))
            if children.get("isLastPage", True):
                break
            start = next_page_start(children, start)
    return large, largest, complete, total_bytes


def fetch_repo_details(session, base_url, repo, details, file_scan=True, max_dir_requests=3000):
    """Build one inventory row. Failures are recorded in the 'error' column, not raised."""
    project_key = repo["project"]["key"]
    slug = repo["slug"]
    api = f"{base_url}/rest/api/1.0/projects/{project_key}/repos/{slug}"
    clone_url = next(
        (link["href"] for link in repo.get("links", {}).get("clone", []) if link.get("name") in ("http", "https")),
        "",
    )
    row = dict.fromkeys(REPO_COLUMNS)
    row.update({
        "project_key": project_key,
        "project_name": repo["project"].get("name", ""),
        "repo_slug": slug,
        "repo_id": repo.get("id"),
        "clone_url": clone_url,
        "is_archived": repo.get("archived", False),
        "visibility": "public" if repo.get("public") else "private",
        "is_fork": "origin" in repo,
        "scanned_date": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
    })
    if not details:
        return row

    errors = []

    def attempt(label, func):
        try:
            return func()
        except Exception as exc:
            errors.append(f"{label}: {exc}")
            return None

    # 204/404 means there is no default branch: either an empty repo or HEAD points to a deleted branch
    def default_branch_info():
        response = api_get(session, f"{api}/branches/default")
        if response.status_code == 200:
            return response.json().get("displayId"), True
        if response.status_code in (204, 404):
            return None, False
        raise RuntimeError(f"HTTP {response.status_code}")

    default_branch, has_default = attempt("default_branch", default_branch_info) or (None, None)
    row["default_branch"] = default_branch

    size_bytes = attempt("size", lambda: fetch_repo_size(session, base_url, project_key, slug))
    if size_bytes is not None:  # left blank (not 0) when unavailable
        row.update({
            "size_in_bytes": size_bytes,
            "size_mb": round(size_bytes / 1024**2, 2),
            "size_gb": round(size_bytes / 1024**3, 4),
        })

    # Emptiness is decided by the branch count, not the default-branch lookup alone
    # details=false skips per-branch plugin metadata (ahead/behind, linked PRs), which is costly on large repos
    row["number_of_branches"] = attempt("branches", lambda: count_paged(session, f"{api}/branches", {"details": "false"}))
    if row["number_of_branches"] is None:
        row["is_empty"] = None if has_default is None else not has_default
    else:
        row["is_empty"] = row["number_of_branches"] == 0
    if has_default is False and row["number_of_branches"]:
        errors.append("default_branch: not found although the repository has branches (HEAD may point to a deleted branch)")

    if row["is_empty"]:
        row.update({"number_of_branches": 0, "number_of_tags": 0, "number_of_commits": 0,
                    "last_commit_date": "No commits", "tip_size_mb": 0})
    else:
        row["number_of_tags"] = attempt("tags", lambda: count_paged(session, f"{api}/tags"))
        info = attempt("commits", lambda: count_commits(session, api))
        timestamp = None
        if info:
            row["number_of_commits"], timestamp = info
        if timestamp:
            moment = datetime.fromtimestamp(timestamp / 1000, tz=timezone.utc)
            row["last_commit_date"] = moment.strftime("%Y-%m-%d %H:%M:%S")
            row["last_commit_days"] = (datetime.now(timezone.utc) - moment).days

    pr_params = {"withAttributes": "false", "withProperties": "false"}  # only counting, skip heavy PR metadata
    row["number_of_prs"] = attempt("prs", lambda: count_paged(session, f"{api}/pull-requests", dict(pr_params, state="ALL")))
    row["number_of_open_prs"] = attempt("open_prs", lambda: count_paged(session, f"{api}/pull-requests", dict(pr_params, state="OPEN")))

    # The LFS admin endpoint returns 200 when enabled and 404 when not; other codes mean "unknown"
    def lfs_status():
        status = api_get(session, f"{base_url}/rest/git-lfs/admin/projects/{project_key}/repos/{slug}/enabled").status_code
        if status in (200, 404):
            return status == 200
        raise RuntimeError(f"HTTP {status} (repo admin permission may be required)")

    row["lfs_enabled"] = attempt("lfs", lfs_status)

    if not file_scan:
        row["large_file_scan"] = "skipped"
    elif row["is_empty"]:
        row.update({"files_over_100mb": 0, "files_over_400mb": 0, "large_file_scan": "complete"})
    else:
        scan = attempt("file_scan", lambda: scan_large_files(session, api, max_dir_requests))
        if scan:
            large, largest, complete, tip_bytes = scan
            large.sort(reverse=True)
            listed = [f"{path} ({size / MB:.1f} MB)" for size, path in large[:MAX_LISTED_LARGE_FILES]]
            if len(large) > MAX_LISTED_LARGE_FILES:
                listed.append(f"... +{len(large) - MAX_LISTED_LARGE_FILES} more")
            row.update({
                "tip_size_mb": round(tip_bytes / MB, 2) if complete else None,
                "files_over_100mb": len(large),
                "files_over_400mb": sum(1 for size, _ in large if size > HUGE_FILE_MB * MB),
                "largest_file_mb": round(largest[0] / MB, 2),
                "largest_file_path": largest[1] or None,
                "large_files": "; ".join(listed) or None,
                "large_file_scan": "complete" if complete else "partial (limit reached)",
            })
        else:
            row["large_file_scan"] = "failed"
    row["error"] = "; ".join(errors) if errors else None
    return row


def write_excel(path, repo_rows, project_rows):
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

    def clean(value):
        # Control characters (e.g. in file paths or server error text) make openpyxl fail the whole save
        return ILLEGAL_CHARACTERS_RE.sub("?", value) if isinstance(value, str) else value

    workbook = Workbook()
    for title, columns, rows in (("Repositories", REPO_COLUMNS, repo_rows), ("Projects", PROJECT_COLUMNS, project_rows)):
        sheet = workbook.active if title == "Repositories" else workbook.create_sheet()
        sheet.title = title
        sheet.append(columns)
        for row in rows:
            sheet.append([clean(row.get(column)) for column in columns])
        sheet.freeze_panes = "A2"
        for index, column in enumerate(columns, start=1):
            width = max([len(column)] + [len(str(row.get(column) or "")) for row in rows[:200]])
            sheet.column_dimensions[sheet.cell(1, index).column_letter].width = min(width + 2, 60)
    workbook.save(path)


def main():
    parser = argparse.ArgumentParser(
        description="List all repositories (with details) for Bitbucket Server projects.",
        epilog="Credentials can also be set via env vars BBS_URL, BBS_USERNAME, BBS_PASSWORD, BBS_TOKEN.",
    )
    parser.add_argument("--bitbucket_url", help="Bitbucket Server URL (or env BBS_URL)")
    parser.add_argument("--username", help="Username (or env BBS_USERNAME)")
    parser.add_argument("--password", help="Password (or env BBS_PASSWORD)")
    parser.add_argument("--token", help="HTTP access token instead of username/password (or env BBS_TOKEN)")
    parser.add_argument("--projects", nargs="+", metavar="KEY", help="Project keys to scan (default: all projects)")
    parser.add_argument("--output", help="Output .xlsx path (default: bbs_project_repo_inventory_<timestamp>.xlsx)")
    parser.add_argument("--no-details", action="store_true",
                        help="Only list repositories (fast); skip size, branch, tag, PR, commit, LFS and large-file lookups")
    parser.add_argument("--no-file-scan", action="store_true",
                        help="Skip the large-file (>100 MB / >400 MB) scan, which makes one request per directory")
    parser.add_argument("--max-dir-requests", type=int, default=3000,
                        help="Max browse requests per repo for the large-file scan (default: 3000)")
    parser.add_argument("--workers", type=int, default=8, help="Parallel workers (default: 8)")
    parser.add_argument("--insecure", action="store_true", help="Skip TLS certificate verification")
    parser.add_argument("--ca-bundle", help="Path to a CA bundle file for internal/self-signed certificates")
    args = parser.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")
    if args.insecure:
        warnings.simplefilter("ignore", InsecureRequestWarning)

    token = args.token or os.getenv("BBS_TOKEN")
    base_url = get_config_value(args.bitbucket_url, "BBS_URL", "Bitbucket Server URL: ").rstrip("/")
    username = password = None
    if not token:
        username = get_config_value(args.username, "BBS_USERNAME", "Bitbucket username: ")
        password = get_config_value(args.password, "BBS_PASSWORD", "Bitbucket password: ", secret=True)

    session = build_session(args, username, password, token)
    check_connection(session, base_url)

    projects = get_projects(session, base_url, args.projects)
    if not projects:
        sys.exit("ERROR: No projects found.")
    print(f"Found {len(projects)} project(s). Listing repositories...")

    repos = []
    for project in projects:
        try:
            project_repos = get_repos(session, base_url, project["key"])
        except (requests.RequestException, RuntimeError, ValueError) as exc:
            logging.error(f"Could not list repositories for {project['key']}: {exc}")
            continue
        print(f"  {project['key']}: {len(project_repos)} repo(s)")
        repos.extend(project_repos)

    details = not args.no_details
    rows = []
    done = 0
    lock = threading.Lock()
    with ThreadPoolExecutor(max_workers=max(1, args.workers)) as executor:
        futures = {
            executor.submit(fetch_repo_details, session, base_url, repo, details,
                            not args.no_file_scan, args.max_dir_requests): repo
            for repo in repos
        }
        for future in as_completed(futures):
            repo = futures[future]
            try:
                rows.append(future.result())
            except Exception as exc:
                logging.error(f"Failed {repo['project']['key']}/{repo['slug']}: {exc}")
                rows.append({"project_key": repo["project"]["key"], "repo_slug": repo["slug"], "error": str(exc)})
            with lock:
                done += 1
                if done % 25 == 0 or done == len(repos):
                    print(f"  Processed {done}/{len(repos)} repositories")

    rows.sort(key=lambda r: (str(r.get("project_key")), str(r.get("repo_slug"))))
    scanned = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    project_rows = []
    for project in projects:
        project_repo_rows = [r for r in rows if r.get("project_key") == project["key"]]
        known_sizes = [r["size_gb"] for r in project_repo_rows if r.get("size_gb") is not None]
        project_rows.append({
            "project_key": project["key"],
            "project_name": project.get("name"),
            "description": project.get("description", ""),
            "is_public": project.get("public", False),
            "number_of_repos": len(project_repo_rows),
            "total_size_gb": round(sum(known_sizes), 4) if details and known_sizes else None,
            "total_tip_size_gb": round(sum(r.get("tip_size_mb") or 0 for r in project_repo_rows) / 1024, 4) if details else None,
            "scanned_date": scanned,
        })

    output = args.output or f"bbs_project_repo_inventory_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    write_excel(output, rows, project_rows)
    failed = sum(1 for r in rows if r.get("error"))
    print(f"\nDone: {len(rows)} repositories across {len(projects)} project(s) -> {os.path.abspath(output)}")
    if failed:
        print(f"WARNING: {failed} repositories had lookup errors; see the 'error' column.")


if __name__ == "__main__":
    main()
