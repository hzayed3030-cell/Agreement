"""
utils/github_sync.py
GitHub synchronization helpers for the Petromaint Agreement and Work Orders {CSA} Streamlit app.
Provides one-click Push ("رفع إلى منصة GitHub"), Browse URL resolution ("تصفح Explore Git Hub"),
and safe Pull ("السحب من منصة GitHub") with conflict protection.
"""

from __future__ import annotations

import datetime
import os
import re
import shutil
import subprocess
from dataclasses import dataclass, field
from typing import Any, Dict, List, Tuple

# Derived cache files that are safely regenerated from data/agreement.xlsx.
# Auto-restoring ONLY these before `git pull` prevents false cache conflicts
# while never touching user data (data/wo_history.json, data/agreement.xlsx, or code).
_AUTO_RESTORE_CACHE_FILES: Tuple[str, ...] = (
    "data/agreement.hash",
    "data/agreement_cache.json",
)


@dataclass
class GitResult:
    ok: bool
    status: str  # "success" | "info" | "warning" | "error"
    title: str
    message: str
    details: str = ""
    commit_hash: str = ""
    commit_url: str = ""
    changed_files: List[str] = field(default_factory=list)


def _run_git(
    args: List[str],
    repo_dir: str,
    timeout: int = 45,
    allow_gcm_interactive: bool = False,
) -> subprocess.CompletedProcess[str]:
    """Execute a git command in repo_dir.

    When allow_gcm_interactive is True (used for explicit user-triggered push/pull),
    Git Credential Manager is permitted to authenticate or refresh credentials via
    Windows Credential Manager / browser OAuth instead of failing immediately.
    """
    env = os.environ.copy()
    env["GIT_TERMINAL_PROMPT"] = "0"
    if allow_gcm_interactive:
        env.pop("GCM_INTERACTIVE", None)
    else:
        env["GCM_INTERACTIVE"] = "never"

    kwargs: Dict[str, Any] = {
        "cwd": repo_dir,
        "capture_output": True,
        "text": True,
        "encoding": "utf-8",
        "errors": "replace",
        "timeout": timeout,
        "env": env,
    }
    if os.name == "nt":
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)

    return subprocess.run(["git", *args], **kwargs)


def normalize_github_url(remote_url: str) -> str:
    """Convert any GitHub HTTPS/SSH remote URL into a clean browsable HTTPS URL."""
    url = str(remote_url or "").strip()
    if not url:
        return ""

    # SSH format: git@github.com:owner/repo.git
    ssh_match = re.match(r"^git@([^:]+):(.+)$", url)
    if ssh_match:
        host, path = ssh_match.group(1), ssh_match.group(2)
        url = f"https://{host}/{path}"
    elif url.startswith("ssh://"):
        url = re.sub(r"^ssh://(?:[^@]+@)?", "https://", url)

    # Strip any embedded credentials from https://user:pass@host/...
    url = re.sub(r"^(https?://)[^/@]+@", r"\1", url)

    if url.endswith(".git"):
        url = url[:-4]
    return url.rstrip("/")


def _sanitize_output(text: str) -> str:
    """Remove any accidentally echoed credentials from git stderr/stdout."""
    cleaned = str(text or "").strip()
    cleaned = re.sub(r"(https?://)[^/\s@]+@", r"\1***@", cleaned)
    return cleaned


def get_repo_info(repo_dir: str) -> Dict[str, Any]:
    """Inspect local git repository metadata, branch, remote URL, and pending changes."""
    info: Dict[str, Any] = {
        "git_available": shutil.which("git") is not None,
        "is_repo": False,
        "branch": "main",
        "remote_url": "",
        "commits_url": "",
        "short_hash": "",
        "last_commit_subject": "",
        "pending_count": 0,
        "unpushed_count": 0,
    }
    if not info["git_available"] or not os.path.isdir(repo_dir):
        return info

    try:
        top = _run_git(["rev-parse", "--is-inside-work-tree"], repo_dir, timeout=10)
        if top.returncode != 0 or top.stdout.strip().lower() != "true":
            return info
        info["is_repo"] = True

        br = _run_git(["rev-parse", "--abbrev-ref", "HEAD"], repo_dir, timeout=10)
        if br.returncode == 0 and br.stdout.strip():
            info["branch"] = br.stdout.strip()

        rem = _run_git(["remote", "get-url", "origin"], repo_dir, timeout=10)
        if rem.returncode == 0 and rem.stdout.strip():
            repo_url = normalize_github_url(rem.stdout.strip())
            info["remote_url"] = repo_url
            if repo_url:
                info["commits_url"] = f"{repo_url}/commits/{info['branch']}"

        head_log = _run_git(["log", "-1", "--format=%h|%s"], repo_dir, timeout=10)
        if head_log.returncode == 0 and "|" in head_log.stdout:
            h, subj = head_log.stdout.strip().split("|", 1)
            info["short_hash"] = h.strip()
            info["last_commit_subject"] = subj.strip()

        st_out = _run_git(["status", "--porcelain"], repo_dir, timeout=10)
        if st_out.returncode == 0:
            lines = [ln for ln in st_out.stdout.splitlines() if ln.strip()]
            info["pending_count"] = len(lines)

        branch = info["branch"]
        if branch and branch != "HEAD":
            ahead = _run_git(["rev-list", "--count", f"origin/{branch}..HEAD"], repo_dir, timeout=10)
            if ahead.returncode == 0 and ahead.stdout.strip().isdigit():
                info["unpushed_count"] = int(ahead.stdout.strip())
    except Exception:
        pass

    return info


def check_remote_updates(repo_dir: str, timeout: int = 8) -> Dict[str, Any]:
    """
    Safely check if the remote GitHub branch has newer commits than local HEAD.
    Designed for one-time startup checks: uses a short timeout and fails silently
    if offline, not a git repo, or git is unavailable.
    """
    result: Dict[str, Any] = {
        "checked": False,
        "update_available": False,
        "behind_count": 0,
        "branch": "",
    }
    if shutil.which("git") is None or not os.path.isdir(repo_dir):
        return result

    try:
        top = _run_git(["rev-parse", "--is-inside-work-tree"], repo_dir, timeout=min(timeout, 5))
        if top.returncode != 0 or top.stdout.strip().lower() != "true":
            return result

        br = _run_git(["rev-parse", "--abbrev-ref", "HEAD"], repo_dir, timeout=min(timeout, 5))
        branch = br.stdout.strip() if br.returncode == 0 else ""
        if not branch or branch == "HEAD":
            return result
        result["branch"] = branch

        # Fetch latest remote refs with a short timeout so offline startups never hang
        fetch_res = _run_git(["fetch", "origin", branch], repo_dir, timeout=timeout)
        if fetch_res.returncode != 0:
            return result

        result["checked"] = True

        # Primary comparison against upstream tracking branch @{u}, with fallback to origin/<branch>
        rev_res = _run_git(["rev-list", "--count", "HEAD..@{u}"], repo_dir, timeout=min(timeout, 5))
        if rev_res.returncode != 0 or not rev_res.stdout.strip().isdigit():
            rev_res = _run_git(["rev-list", "--count", f"HEAD..origin/{branch}"], repo_dir, timeout=min(timeout, 5))

        if rev_res.returncode == 0 and rev_res.stdout.strip().isdigit():
            behind = int(rev_res.stdout.strip())
            result["behind_count"] = behind
            result["update_available"] = behind > 0
    except Exception:
        # Fail silently on timeout, network errors, or unexpected git issues
        return result

    return result


def push_to_github(repo_dir: str) -> GitResult:
    """Stage all tracked/untracked changes (respecting .gitignore), commit, and push to origin."""
    info = get_repo_info(repo_dir)
    if not info["git_available"]:
        return GitResult(
            ok=False,
            status="error",
            title="Git غير مثبت",
            message="لم يتم العثور على أداة Git في النظام (git is not available in PATH).",
        )
    if not info["is_repo"]:
        return GitResult(
            ok=False,
            status="error",
            title="المجلد ليس مستودع Git",
            message="هذا المشروع غير مرتبط بمستودع Git صالح.",
        )
    if not info["remote_url"]:
        return GitResult(
            ok=False,
            status="error",
            title="لا يوجد رابط Remote (origin)",
            message="لم يتم ضبط مستودع GitHub البعيد (origin) لهذا المشروع.",
        )

    branch = info["branch"]
    if not branch or branch == "HEAD":
        return GitResult(
            ok=False,
            status="warning",
            title="حالة الفرع غير محددة (Detached HEAD)",
            message="يرجى التبديل إلى فرع رئيسي مثل main قبل الرفع إلى GitHub.",
        )

    try:
        committed_files: List[str] = []
        created_commit = False

        # 1. Stage local modifications (respects .gitignore)
        st_res = _run_git(["status", "--porcelain"], repo_dir, timeout=15)
        if st_res.returncode != 0:
            return GitResult(
                ok=False,
                status="error",
                title="فشل فحص حالة الملفات",
                message="تعذر قراءة حالة الملفات المحلية عبر git status.",
                details=_sanitize_output(st_res.stderr or st_res.stdout),
            )

        if st_res.stdout.strip():
            add_res = _run_git(["add", "-A"], repo_dir, timeout=20)
            if add_res.returncode != 0:
                return GitResult(
                    ok=False,
                    status="error",
                    title="فشل تجهيز الملفات للرفع",
                    message="حدث خطأ أثناء تنفيذ git add -A.",
                    details=_sanitize_output(add_res.stderr or add_res.stdout),
                )

            staged_res = _run_git(["diff", "--cached", "--name-only"], repo_dir, timeout=15)
            committed_files = [f.strip() for f in staged_res.stdout.splitlines() if f.strip()]

            if committed_files:
                ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                if len(committed_files) <= 3:
                    summary = ", ".join(committed_files)
                else:
                    summary = f"{len(committed_files)} files"
                commit_msg = f"Update from Agreement App ({ts}) — {summary}"

                commit_res = _run_git(["commit", "-m", commit_msg], repo_dir, timeout=25)
                if commit_res.returncode != 0:
                    return GitResult(
                        ok=False,
                        status="error",
                        title="فشل حفظ التعديلات (git commit)",
                        message="تعذر إنشاء Commit للتعديلات المحلية.",
                        details=_sanitize_output(commit_res.stderr or commit_res.stdout),
                    )
                created_commit = True

        # 2. Check if there are commits ahead of origin/<branch>
        ahead_res = _run_git(["rev-list", "--count", f"origin/{branch}..HEAD"], repo_dir, timeout=15)
        ahead_count = int(ahead_res.stdout.strip()) if (ahead_res.returncode == 0 and ahead_res.stdout.strip().isdigit()) else (1 if created_commit else 0)

        if not created_commit and ahead_count == 0:
            return GitResult(
                ok=True,
                status="info",
                title="لا توجد تعديلات جديدة للرفع",
                message=f"المستودع على الفرع `{branch}` محدث بالفعل على GitHub (Already up to date).",
                commit_hash=info["short_hash"],
                commit_url=info["commits_url"],
            )

        # 3. Push to origin/<branch>
        push_res = _run_git(
            ["push", "origin", branch],
            repo_dir,
            timeout=90,
            allow_gcm_interactive=True,
        )
        if push_res.returncode != 0:
            err_txt = _sanitize_output(push_res.stderr or push_res.stdout)
            low = err_txt.lower()
            if any(k in low for k in ("non-fast-forward", "fetch first", "rejected", "updates were rejected")):
                return GitResult(
                    ok=False,
                    status="warning",
                    title="توجد تعديلات أحدث على GitHub",
                    message=(
                        "تم حفظ التعديلات محلياً، ولكن GitHub يحتوي على تعديلات أحدث. "
                        "اضغط على **السحب من منصة GitHub** أولاً لدمجها، ثم اضغط **رفع إلى منصة GitHub** مرة أخرى."
                    ),
                    details=err_txt,
                    changed_files=committed_files,
                )
            return GitResult(
                ok=False,
                status="error",
                title="فشل الرفع إلى GitHub (git push)",
                message="تعذر رفع التعديلات إلى منصة GitHub. تحقق من الاتصال بالإنترنت أو صلاحيات الدخول.",
                details=err_txt,
                changed_files=committed_files,
            )

        # 4. Read new HEAD hash
        head_res = _run_git(["rev-parse", "--short", "HEAD"], repo_dir, timeout=10)
        new_hash = head_res.stdout.strip() if head_res.returncode == 0 else info["short_hash"]
        commit_url = f"{info['remote_url']}/commit/{new_hash}" if (info["remote_url"] and new_hash) else info["commits_url"]

        if committed_files:
            msg = f"تم رفع {len(committed_files)} ملف/ملفات فوراً إلى GitHub على الفرع `{branch}` (Commit `{new_hash}`)."
        else:
            msg = f"تم رفع {ahead_count} تحديث/تحديثات محلية إلى GitHub على الفرع `{branch}` (Commit `{new_hash}`)."

        dep_changed = any(
            os.path.basename(f).lower() in ("requirements.txt", "packages.txt")
            for f in (committed_files or [])
        )
        if dep_changed:
            msg += (
                "\n⚠️ تنبيه: تم تعديل ملف التبعيات (requirements.txt / packages.txt) — "
                "يُرجى عمل Reboot app مرة واحدة من share.streamlit.io لتثبيت الحزم الجديدة على السحابة."
            )
        else:
            msg += " سيتحدث رابط الـ Deploy تلقائياً خلال دقيقة."

        return GitResult(
            ok=True,
            status="success",
            title="تم الرفع بنجاح إلى GitHub",
            message=msg,
            details=_sanitize_output(push_res.stderr or push_res.stdout),
            commit_hash=new_hash,
            commit_url=commit_url,
            changed_files=committed_files,
        )

    except subprocess.TimeoutExpired:
        return GitResult(
            ok=False,
            status="error",
            title="انتهت مهلة الاتصال بـ GitHub",
            message="استغرقت عملية الرفع وقتاً طويلاً (Timeout). تحقق من اتصال الإنترنت وحاول مرة أخرى.",
        )
    except Exception as exc:
        return GitResult(
            ok=False,
            status="error",
            title="خطأ غير متوقع أثناء الرفع",
            message=str(exc),
        )


def _restore_derived_cache_files(repo_dir: str, incoming_files: List[str]) -> List[str]:
    """
    Safely restore ONLY tracked & modified derived cache files (or remove stale untracked
    copies that would block an incoming pull) before `git pull`.
    Never touches data/wo_history.json, data/agreement.xlsx, or source code.
    """
    restored: List[str] = []
    incoming_set = {f.replace("\\", "/").strip() for f in incoming_files}

    for rel_path in _AUTO_RESTORE_CACHE_FILES:
        ls_res = _run_git(["ls-files", "--", rel_path], repo_dir, timeout=10)
        is_tracked = ls_res.returncode == 0 and bool(ls_res.stdout.strip())

        if is_tracked:
            st_res = _run_git(["status", "--porcelain", "--", rel_path], repo_dir, timeout=10)
            if st_res.returncode == 0 and st_res.stdout.strip():
                res = _run_git(["restore", "--worktree", "--staged", "--", rel_path], repo_dir, timeout=15)
                if res.returncode != 0:
                    res = _run_git(["checkout", "HEAD", "--", rel_path], repo_dir, timeout=15)
                if res.returncode == 0:
                    restored.append(rel_path)
        elif rel_path in incoming_set:
            abs_path = os.path.join(repo_dir, *rel_path.split("/"))
            if os.path.isfile(abs_path):
                try:
                    os.remove(abs_path)
                    restored.append(rel_path)
                except OSError:
                    pass

    return restored


def pull_from_github(repo_dir: str) -> GitResult:
    """Fetch and safely pull latest changes from origin/<branch>, auto-aborting broken merges."""
    info = get_repo_info(repo_dir)
    if not info["git_available"]:
        return GitResult(
            ok=False,
            status="error",
            title="Git غير مثبت",
            message="لم يتم العثور على أداة Git في النظام (git is not available in PATH).",
        )
    if not info["is_repo"]:
        return GitResult(
            ok=False,
            status="error",
            title="المجلد ليس مستودع Git",
            message="هذا المشروع غير مرتبط بمستودع Git صالح.",
        )
    if not info["remote_url"]:
        return GitResult(
            ok=False,
            status="error",
            title="لا يوجد رابط Remote (origin)",
            message="لم يتم ضبط مستودع GitHub البعيد (origin) لهذا المشروع.",
        )

    branch = info["branch"]
    if not branch or branch == "HEAD":
        return GitResult(
            ok=False,
            status="warning",
            title="حالة الفرع غير محددة (Detached HEAD)",
            message="يرجى التبديل إلى فرع رئيسي مثل main قبل السحب من GitHub.",
        )

    try:
        # 1. Fetch remote changes first
        fetch_res = _run_git(
            ["fetch", "origin", branch],
            repo_dir,
            timeout=45,
            allow_gcm_interactive=True,
        )
        if fetch_res.returncode != 0:
            return GitResult(
                ok=False,
                status="error",
                title="فشل الاتصال بـ GitHub (git fetch)",
                message="تعذر جلب التحديثات من منصة GitHub. تحقق من الاتصال بالإنترنت.",
                details=_sanitize_output(fetch_res.stderr or fetch_res.stdout),
            )

        # 2. Check how many commits are behind origin/<branch>
        behind_res = _run_git(["rev-list", "--count", f"HEAD..origin/{branch}"], repo_dir, timeout=15)
        behind_count = int(behind_res.stdout.strip()) if (behind_res.returncode == 0 and behind_res.stdout.strip().isdigit()) else 0

        if behind_count == 0:
            return GitResult(
                ok=True,
                status="info",
                title="النسخة المحلية محدثة بالفعل",
                message=f"لا توجد تعديلات جديدة على GitHub على الفرع `{branch}` (Already up to date).",
                commit_hash=info["short_hash"],
                commit_url=info["commits_url"],
            )

        # Capture incoming commits & files before pulling
        inc_log = _run_git(["log", "--oneline", f"HEAD..origin/{branch}"], repo_dir, timeout=15)
        inc_files_res = _run_git(["diff", "--name-only", f"HEAD..origin/{branch}"], repo_dir, timeout=15)
        incoming_files = [f.strip() for f in inc_files_res.stdout.splitlines() if f.strip()]

        # 3. Preventive safeguard: restore ONLY derived cache files if dirty/blocking
        _restore_derived_cache_files(repo_dir, incoming_files)

        # 4. Perform safe pull
        pull_res = _run_git(
            ["pull", "--no-edit", "origin", branch],
            repo_dir,
            timeout=90,
            allow_gcm_interactive=True,
        )
        if pull_res.returncode != 0:
            err_txt = _sanitize_output(pull_res.stderr or pull_res.stdout)
            # Protect live app from conflict markers if a merge conflict started
            merge_head = os.path.join(repo_dir, ".git", "MERGE_HEAD")
            if os.path.exists(merge_head):
                _run_git(["merge", "--abort"], repo_dir, timeout=15)
                return GitResult(
                    ok=False,
                    status="warning",
                    title="تعارض في التعديلات (Merge Conflict)",
                    message=(
                        "توجد تعديلات متعارضة بين النسخة المحلية و GitHub. "
                        "تم إلغاء الدمج تلقائياً لحماية ملفات التطبيق من التعطل. يرجى حل التعارض يدوياً."
                    ),
                    details=err_txt,
                )

            low = err_txt.lower()
            if "overwritten by merge" in low or "local changes" in low:
                return GitResult(
                    ok=False,
                    status="warning",
                    title="توجد تعديلات محلية غير مرفوعة",
                    message=(
                        "تعذر سحب التعديلات لأن لديك تعديلات محلية غير محفوظة في نفس الملفات. "
                        "اضغط **رفع إلى منصة GitHub** لحفظ تعديلاتك أولاً أو تراجع عنها ثم أعد المحاولة."
                    ),
                    details=err_txt,
                )

            return GitResult(
                ok=False,
                status="error",
                title="فشل سحب التعديلات (git pull)",
                message="حدث خطأ أثناء سحب التعديلات من GitHub.",
                details=err_txt,
            )

        head_res = _run_git(["rev-parse", "--short", "HEAD"], repo_dir, timeout=10)
        new_hash = head_res.stdout.strip() if head_res.returncode == 0 else info["short_hash"]
        commit_url = f"{info['remote_url']}/commits/{branch}" if info["remote_url"] else ""

        details_parts = []
        if inc_log.stdout.strip():
            details_parts.append(inc_log.stdout.strip())
        pull_out = _sanitize_output(pull_res.stdout)
        if pull_out:
            details_parts.append(pull_out)

        return GitResult(
            ok=True,
            status="success",
            title="تم سحب التعديلات بنجاح من GitHub",
            message=f"تم سحب {behind_count} تحديث/تحديثات جديدة من الفرع `{branch}` (الحالي: `{new_hash}`).",
            details="\n\n".join(details_parts),
            commit_hash=new_hash,
            commit_url=commit_url,
            changed_files=incoming_files,
        )

    except subprocess.TimeoutExpired:
        return GitResult(
            ok=False,
            status="error",
            title="انتهت مهلة الاتصال بـ GitHub",
            message="استغرقت عملية السحب وقتاً طويلاً (Timeout). تحقق من اتصال الإنترنت وحاول مرة أخرى.",
        )
    except Exception as exc:
        return GitResult(
            ok=False,
            status="error",
            title="خطأ غير متوقع أثناء السحب",
            message=str(exc),
        )
