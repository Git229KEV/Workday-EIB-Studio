"""
Workday Accounting Journal EIB Ingest Studio — Hardened Desktop Application Bridge.

Security controls implemented:
- F-04: Strict Base64/size/extension/content/parser validation with private per-user staging
- F-05: Local-only pywebview, deny-by-default WebView2 navigation policy, origin guard, minimal API surface
- F-06: Server-side SelectionRegistry with opaque IDs, realpath/commonpath containment, TOCTOU validation
- F-07: Explicit opt-in for external AI, local deterministic default, organization kill-switch
- F-08: Per-user ACL-restricted staging, random exclusive filenames, automatic stale/exit cleanup
- F-10: Generic user-facing errors with correlation IDs and redacted local logging
"""

import atexit
import os
import subprocess
import sys
import urllib.parse
import webbrowser

import webview

# Support PyInstaller runtime extraction path
if hasattr(sys, "_MEIPASS"):
    BASE_DIR = sys._MEIPASS
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Ensure current working directory is the executable's folder (not _MEIPASS temp folder)
if getattr(sys, "frozen", False):
    os.chdir(os.path.dirname(os.path.abspath(sys.executable)))
else:
    os.chdir(os.path.dirname(os.path.abspath(__file__)))

from claude_agent import get_claude_agent, is_external_ai_disabled_by_policy
from fabric_connector import get_fabric_connector
from run_agent import (
    MAX_BULK_FILES,
    TARGET_TEMPLATES,
    analyze_schema as run_agent_analyze_schema,
    load_source_dataframe,
    pd,
    process_journal as run_agent_process,
    resolve_target_file,
)
from security_utils import (
    SelectionRegistry,
    UserValidationError,
    cleanup_stale_staged_files,
    create_private_staged_file,
    get_security_logger,
    is_allowed_navigation_url,
    is_within_root,
    safe_error,
    safe_remove_file,
    sanitize_output_filename,
    sanitize_output_prefix,
    validate_base64_upload,
    validate_extension,
    validate_file_content,
)

logger = get_security_logger("desktop_app")

_VALID_TEMPLATE_IDS = frozenset(t["id"].lower() for t in TARGET_TEMPLATES) | frozenset(
    t["version"].lower() for t in TARGET_TEMPLATES
)


def _validate_template_id(target_template: str) -> str:
    if not isinstance(target_template, str) or not target_template.strip():
        return "v45"
    cleaned = target_template.strip().lower()
    if cleaned not in _VALID_TEMPLATE_IDS:
        raise UserValidationError("Invalid target Workday EIB template selection.")
    return cleaned


class DesktopApi:
    """
    Minimal hardened Python/JS bridge callable from the trusted local frontend via window.pywebview.api.

    Audited bridge surface & authorization summary:
    - Read-only metadata: get_version, is_desktop, get_default_paths, get_claude_status, get_fabric_status
    - Credential/config management (OS Credential Manager / DPAPI only):
      set_claude_config, clear_claude_credentials, test_claude_connection,
      set_fabric_config, logout_fabric, test_fabric_connection, fetch_fabric_companies
    - File/folder selection & private staging (registers opaque IDs in SelectionRegistry):
      select_file, stage_uploaded_file, remove_queued_file, clear_queued_files, select_folder, query_fabric_journal
    - Schema inspection & EIB processing (accepts ONLY registered opaque IDs + sanitized filenames):
      inspect_source_file, analyze_schema, process_journal, process_bulk
    - Post-processing launch (accepts ONLY registered app output IDs or registered dir IDs):
      open_in_explorer, open_in_excel
    """

    def __init__(self, allowed_html_path: str | None = None):
        self._window = None
        self._allowed_html_path = os.path.realpath(
            allowed_html_path or os.path.join(BASE_DIR, "frontend", "index.html")
        )
        self._allowed_loopback_origin: str | None = None
        self._registry = SelectionRegistry()
        self._default_output_dir = os.path.abspath("output")
        os.makedirs(self._default_output_dir, exist_ok=True)
        self._default_output_dir_id = self._registry.register_output_dir(
            self._default_output_dir, is_default=True
        )
        # F-08: Clean up stale staged files from previous/crashed sessions on startup
        cleanup_stale_staged_files(max_age_seconds=3600)
        atexit.register(self._on_app_exit)

    def _on_app_exit(self):
        try:
            self._registry.cleanup_all_staged()
        except Exception:
            pass

    def _assert_trusted_origin(self) -> None:
        """
        F-05: Verifies the active webview page URL is our exact trusted local application page
        before executing any privileged Python operation.
        """
        if self._window is None:
            return
        try:
            current_url = self._window.get_current_url()
        except Exception:
            return
        if not current_url:
            return
        if not is_allowed_navigation_url(
            current_url,
            self._allowed_html_path,
            allowed_loopback_origin=self._allowed_loopback_origin,
        ):
            logger.error("event=bridge_origin_rejected")
            raise UserValidationError("Bridge access denied for untrusted page origin.")

    def get_version(self):
        self._assert_trusted_origin()
        return "Workday Accounting Journal EIB Ingest Studio — Enterprise Desktop (Hardened v2.0)"

    def is_desktop(self):
        self._assert_trusted_origin()
        return True

    # ------------------------------------------------------------------
    # CLAUDE AI CONFIGURATION & PRIVACY CONTROLS (F-01, F-07, F-10)
    # ------------------------------------------------------------------
    def get_claude_status(self):
        """Returns non-secret Claude AI Agent status, policy state, and opt-in state."""
        try:
            self._assert_trusted_origin()
            agent = get_claude_agent()
            return {"success": True, **agent.get_status()}
        except Exception as e:
            return safe_error("get_claude_status", e)

    def set_claude_config(self, api_key=None, model=None, ai_enabled=None, ai_consent_acknowledged=None):
        """Saves Claude settings; API key is stored ONLY in Windows Credential Manager."""
        try:
            self._assert_trusted_origin()
            agent = get_claude_agent()
            ok = agent.set_config(
                api_key=api_key,
                model=model,
                ai_enabled=ai_enabled,
                ai_consent_acknowledged=ai_consent_acknowledged,
            )
            return {"success": ok, "status": agent.get_status()}
        except Exception as e:
            return safe_error("set_claude_config", e)

    def clear_claude_credentials(self):
        """Deletes the Anthropic API key from Windows Credential Manager and disables AI mode."""
        try:
            self._assert_trusted_origin()
            agent = get_claude_agent()
            agent.clear_credentials()
            return {"success": True, "status": agent.get_status()}
        except Exception as e:
            return safe_error("clear_claude_credentials", e)

    def test_claude_connection(self):
        """Tests live connectivity to Anthropic Messages API."""
        try:
            self._assert_trusted_origin()
            agent = get_claude_agent()
            return agent.test_connection()
        except Exception as e:
            return safe_error("test_claude_connection", e)

    # ------------------------------------------------------------------
    # MICROSOFT FABRIC CONNECTOR (F-02, F-03, F-08, F-10)
    # ------------------------------------------------------------------
    def get_fabric_status(self):
        """Returns non-secret Microsoft Fabric config, ODBC driver status, and company list."""
        try:
            self._assert_trusted_origin()
            fc = get_fabric_connector()
            return {"success": True, **fc.get_status()}
        except Exception as e:
            return safe_error("get_fabric_status", e)

    def set_fabric_config(self, server=None, database=None, workspace=None, auth_mode=None, username=None, secret=None):
        """Saves non-secret Fabric config in restricted JSON and secret ONLY in Windows Credential Manager."""
        try:
            self._assert_trusted_origin()
            fc = get_fabric_connector()
            ok = fc.save_config(
                server=server,
                database=database,
                workspace=workspace,
                auth_mode=auth_mode,
                username=username,
                secret=secret,
            )
            return {"success": ok, "status": fc.get_status()}
        except Exception as e:
            return safe_error("set_fabric_config", e)

    def logout_fabric(self):
        """Clears persisted DPAPI MSAL token cache and Fabric credentials from Windows Credential Manager."""
        try:
            self._assert_trusted_origin()
            fc = get_fabric_connector()
            fc.logout()
            return {"success": True, "status": fc.get_status()}
        except Exception as e:
            return safe_error("logout_fabric", e)

    def test_fabric_connection(self):
        """Tests live connectivity to Microsoft Fabric."""
        try:
            self._assert_trusted_origin()
            fc = get_fabric_connector()
            return fc.test_connection()
        except Exception as e:
            return safe_error("test_fabric_connection", e)

    def fetch_fabric_companies(self):
        """Loads distinct CompanyKey and CompanyCode entries live from [gold].[DimCompany]."""
        try:
            self._assert_trusted_origin()
            fc = get_fabric_connector()
            return fc.fetch_companies()
        except Exception as e:
            return safe_error("fetch_fabric_companies", e)

    def query_fabric_journal(
        self, company_key, company_code, from_year, from_period, to_year=None, to_period=None, target_template="v45"
    ):
        """
        Runs the parameterized Fabric GL query, stages CSV into private ACL storage,
        registers it in SelectionRegistry, and returns an opaque file_id.
        """
        try:
            self._assert_trusted_origin()
            tpl_id = _validate_template_id(target_template)
            fc = get_fabric_connector()
            res = fc.execute_journal_query(
                company_key=company_key,
                company_code=company_code,
                from_year=from_year,
                from_period=from_period,
                to_year=to_year,
                to_period=to_period,
            )
            if not res.get("success"):
                return res

            staged_path = res.pop("filepath")
            display_name = res.get("filename", "Fabric_Extract.csv")
            try:
                file_id = self._registry.register_source(
                    staged_path,
                    display_name=display_name,
                    created_by_app=True,
                    kind="fabric_extract",
                )
            except Exception:
                safe_remove_file(staged_path)
                raise

            schema = {}
            try:
                tpl_path = resolve_target_file(tpl_id)
                schema = run_agent_analyze_schema(staged_path, tpl_path, use_claude=False)
            except Exception:
                schema = {}

            res["file_id"] = file_id
            res["source_columns"] = schema.get("source_columns", res.get("columns", []))
            res["intercompany_source_col"] = schema.get("intercompany_source_col")
            res["auto_discovered_mappings"] = schema.get("auto_discovered_mappings", [])
            res["unmapped_populated_columns"] = schema.get("unmapped_populated_columns", [])
            return res
        except Exception as e:
            return safe_error("query_fabric_journal", e, "Microsoft Fabric query failed. Check connection and logs.")

    # ------------------------------------------------------------------
    # SELECTION REGISTRY, UPLOAD VALIDATION & FILE PICKERS (F-04, F-06, F-08)
    # ------------------------------------------------------------------
    def get_default_paths(self):
        """Returns default approved output directory ID and display name."""
        try:
            self._assert_trusted_origin()
            return {
                "success": True,
                "default_output_dir_id": self._default_output_dir_id,
                "default_output_dir": self._default_output_dir,
                "max_bulk_files": MAX_BULK_FILES,
            }
        except Exception as e:
            return safe_error("get_default_paths", e)

    def select_file(self, allow_multiple=True, target_template="v45"):
        """Opens native OS file dialog (.xlsx, .csv only) and registers selected files server-side."""
        try:
            self._assert_trusted_origin()
            _validate_template_id(target_template)
            if not self._window:
                return {"success": False, "file_id": None, "files": []}
            result = self._window.create_file_dialog(
                webview.OPEN_DIALOG,
                allow_multiple=bool(allow_multiple),
                file_types=("Excel and CSV Files (*.xlsx;*.csv)",),
            )
            if not result or len(result) == 0:
                return {"success": False, "cancelled": True, "file_id": None, "files": []}

            selected_list = list(result)
            exceeded = len(selected_list) > MAX_BULK_FILES
            capped = selected_list[:MAX_BULK_FILES]

            files_data = []
            rejected = []
            for p in capped:
                try:
                    ext = validate_extension(p)
                    file_id = self._registry.register_source(
                        p,
                        display_name=os.path.basename(p),
                        created_by_app=False,
                        kind="native_source",
                    )
                    files_data.append({
                        "success": True,
                        "file_id": file_id,
                        "filename": os.path.basename(p),
                        "size": os.path.getsize(p),
                        "format": ext.upper().lstrip("."),
                    })
                except Exception as item_exc:
                    err = safe_error("select_file_item", item_exc)
                    rejected.append({"filename": os.path.basename(str(p)), "error": err["error"]})

            if not files_data:
                first_err = rejected[0]["error"] if rejected else "No valid .xlsx or .csv files were selected."
                return {"success": False, "error": first_err, "files": [], "rejected": rejected}

            first = files_data[0]
            return {
                "success": True,
                "file_id": first["file_id"],
                "filename": first["filename"],
                "size": first["size"],
                "format": first["format"],
                "files": files_data,
                "rejected": rejected,
                "exceeded_limit": exceeded,
                "selected_count": len(selected_list),
                "max_bulk_files": MAX_BULK_FILES,
            }
        except Exception as e:
            return safe_error("select_file", e, "Unable to open file picker.")

    def stage_uploaded_file(self, filename, base64_data, target_template="v45"):
        """
        F-04 & F-06 & F-08:
        - Enforces extension allowlist (.csv, .xlsx), pre-decode & post-decode size limit (20 MiB),
          strict Base64 validation, non-empty content
        - Writes to a per-user ACL-restricted staging directory with a random uuid4 filename (O_EXCL)
        - Validates actual XLSX (ZIP/openpyxl read-only + resource limits) or CSV (UTF-8 + limits)
        - Immediately deletes staged file on ANY validation error
        - Returns opaque file_id (keeps physical staging path private to Python)
        """
        staged_path = None
        try:
            self._assert_trusted_origin()
            tpl_id = _validate_template_id(target_template)
            display_name, ext, raw_bytes = validate_base64_upload(filename, base64_data)
            staged_path = create_private_staged_file("staging", ext, raw_bytes)

            # Validate actual parsed file structure before registering
            validate_file_content(staged_path, expected_ext=ext)

            file_id = self._registry.register_source(
                staged_path,
                display_name=display_name,
                created_by_app=True,
                kind="staged_upload",
            )
            info = self.inspect_source_file(file_id, target_template=tpl_id)
            if not info.get("success"):
                self._registry.remove_source(file_id)
                return info

            return {
                "success": True,
                "file_id": file_id,
                "filename": display_name,
                "size": len(raw_bytes),
                "total_rows": info.get("total_rows"),
                "total_journals": info.get("total_journals"),
                "format": info.get("format"),
                "auto_discovered_mappings": info.get("auto_discovered_mappings", []),
                "intercompany_source_col": info.get("intercompany_source_col"),
                "unmapped_populated_columns": info.get("unmapped_populated_columns", []),
            }
        except Exception as e:
            if staged_path:
                safe_remove_file(staged_path)
            return safe_error("stage_uploaded_file", e, "Uploaded file failed security validation.")

    def remove_queued_file(self, file_id):
        """Removes a registered source file entry and deletes any app-created staged copy."""
        try:
            self._assert_trusted_origin()
            if not isinstance(file_id, str) or not file_id.startswith("src_"):
                raise UserValidationError("Invalid file reference.")
            self._registry.remove_source(file_id)
            return {"success": True}
        except Exception as e:
            return safe_error("remove_queued_file", e)

    def clear_queued_files(self):
        """Clears all queued source entries and removes app-created staged copies (never user originals)."""
        try:
            self._assert_trusted_origin()
            self._registry.clear_sources()
            return {"success": True}
        except Exception as e:
            return safe_error("clear_queued_files", e)

    def select_folder(self):
        """Opens native OS folder chooser dialog and registers selected folder server-side."""
        try:
            self._assert_trusted_origin()
            if not self._window:
                return {"success": False, "dir_id": None}
            result = self._window.create_file_dialog(webview.FOLDER_DIALOG)
            if result and len(result) > 0:
                selected_folder = result[0]
                dir_id = self._registry.register_output_dir(selected_folder, is_default=False)
                return {
                    "success": True,
                    "dir_id": dir_id,
                    "display_path": os.path.realpath(selected_folder),
                }
            return {"success": False, "cancelled": True, "dir_id": None}
        except Exception as e:
            return safe_error("select_folder", e, "Unable to open folder picker.")

    # ------------------------------------------------------------------
    # SCHEMA INSPECTION & EIB PROCESSING (F-06, F-07, F-11)
    # ------------------------------------------------------------------
    def inspect_source_file(self, file_id, target_template="v45"):
        """Inspects a registered source file by opaque file_id (rejects arbitrary paths)."""
        try:
            self._assert_trusted_origin()
            tpl_id = _validate_template_id(target_template)
            entry = self._registry.resolve_source(file_id, revalidate=True)
            resolved = entry["path"]

            df = load_source_dataframe(resolved)
            seen_keys = []
            for _, row in df.iterrows():
                key = (
                    row.get("HeaderKey")
                    if "HeaderKey" in row and pd.notna(row.get("HeaderKey"))
                    else (row.get("JournalKey") or row.get("AccountingJournalID"))
                )
                if key not in seen_keys:
                    seen_keys.append(key)
            ext = entry["ext"].upper().lstrip(".") or "XLSX"

            schema = {}
            try:
                tpl_path = resolve_target_file(tpl_id)
                schema = run_agent_analyze_schema(resolved, tpl_path, use_claude=False)
            except Exception:
                schema = {}

            return {
                "success": True,
                "file_id": file_id,
                "filename": entry["display_name"],
                "size": os.path.getsize(resolved),
                "total_rows": len(df),
                "total_journals": max(len(seen_keys), 1) if len(df) > 0 else 0,
                "format": ext,
                "source_columns": schema.get("source_columns", []),
                "intercompany_source_col": schema.get("intercompany_source_col"),
                "auto_discovered_mappings": schema.get("auto_discovered_mappings", []),
                "unmapped_populated_columns": schema.get("unmapped_populated_columns", []),
            }
        except Exception as e:
            return safe_error("inspect_source_file", e, "Unable to inspect source file.")

    def analyze_schema(self, file_id, target_template="v45"):
        """Analyzes schema of a registered source file by opaque file_id (rejects arbitrary paths)."""
        try:
            self._assert_trusted_origin()
            tpl_id = _validate_template_id(target_template)
            entry = self._registry.resolve_source(file_id, revalidate=True)
            tpl_path = resolve_target_file(tpl_id)
            report = run_agent_analyze_schema(entry["path"], tpl_path, use_claude=False)
            return {
                "success": True,
                "file_id": file_id,
                "template_version": report.get("template_version"),
                "total_rows": report.get("total_rows"),
                "source_columns": report.get("source_columns", []),
                "intercompany_source_col": report.get("intercompany_source_col"),
                "auto_discovered_mappings": report.get("auto_discovered_mappings", []),
                "unmapped_populated_columns": report.get("unmapped_populated_columns", []),
            }
        except Exception as e:
            return safe_error("analyze_schema", e, "Schema analysis failed.")

    def process_journal(
        self, file_id, target_template="v45", output_dir_id=None, output_filename=None, use_claude=True
    ):
        """
        Executes Workday EIB ingestion for a registered source file_id into a registered output_dir_id.
        Claude AI Agent handles the full mapping when configured & opted-in; Local Rule Engine serves
        as automatic fallback whenever Claude is unavailable, offline, not opted-in, or disabled by policy.
        """
        try:
            self._assert_trusted_origin()
            tpl_id = _validate_template_id(target_template)
            entry = self._registry.resolve_source(file_id, revalidate=True)
            approved_dir = self._registry.resolve_output_dir(output_dir_id)

            default_stem = os.path.splitext(entry["display_name"])[0] or "Workday_Journal"
            safe_name = sanitize_output_filename(
                output_filename if (output_filename and str(output_filename).strip()) else default_stem,
                default_stem=default_stem,
            )
            out_path = os.path.join(approved_dir, safe_name)
            if not is_within_root(out_path, approved_dir):
                raise UserValidationError("Output path escaped the approved destination directory.")

            # Primary: Claude AI Agent (when opted-in & permitted by policy); Fallback: Local Rule Engine
            effective_use_claude = False
            fallback_reason = None
            if bool(use_claude):
                if is_external_ai_disabled_by_policy():
                    fallback_reason = "External AI disabled by organization policy; fell back to Local Rule Engine."
                else:
                    agent = get_claude_agent()
                    if agent.is_opted_in():
                        effective_use_claude = True
                    elif not agent.is_available():
                        fallback_reason = "Anthropic API key not configured; fell back to Local Rule Engine."
                    else:
                        fallback_reason = "Claude AI opt-in consent not enabled; fell back to Local Rule Engine."
            else:
                fallback_reason = "Local Rule Engine (Fallback Mode) selected."

            target_path = resolve_target_file(tpl_id)
            res = run_agent_process(
                source_file=entry["path"],
                excel_template=target_path,
                output_file=out_path,
                output_dir=approved_dir,
                use_claude=effective_use_claude,
            )

            if not res.get("success"):
                return {
                    "success": False,
                    "error": res.get("error") or "Accounting integrity validation failed.",
                    "integrity_passed": False,
                    "integrity_errors": res.get("integrity_errors", []),
                    "summary": {
                        "total_lines_written": res.get("total_lines_written", 0),
                        "total_debit": res.get("total_debit", 0.0),
                        "total_credit": res.get("total_credit", 0.0),
                        "variance": res.get("variance", 0.0),
                        "is_balanced": False,
                    },
                }

            output_id = self._registry.register_output_file(out_path, approved_dir)

            # Strip internal filesystem paths before returning summary to frontend
            safe_summary = {
                "template_version": res.get("template_version"),
                "mapping_engine": res.get("mapping_engine", "local_fallback"),
                "claude_core_fields_mapped": res.get("claude_core_fields_mapped", 0),
                "fallback_reason": res.get("fallback_reason") or fallback_reason,
                "total_journals": res.get("total_journals", 0),
                "total_lines_written": res.get("total_lines_written", 0),
                "total_source_rows": res.get("total_source_rows", 0),
                "spend_categories_mapped": res.get("spend_categories_mapped", 0),
                "intercompany_mapped_count": res.get("intercompany_mapped_count", 0),
                "auto_mapped_columns": res.get("auto_mapped_columns", []),
                "total_debit": res.get("total_debit", 0.0),
                "total_credit": res.get("total_credit", 0.0),
                "variance": res.get("variance", 0.0),
                "is_balanced": res.get("is_balanced", False),
                "integrity_passed": res.get("integrity_passed", True),
                "claude_ai": (
                    {
                        "used_ai": bool(res["claude_ai"].get("used_ai")),
                        "model": res["claude_ai"].get("model"),
                        "privacy_mode": res["claude_ai"].get("privacy_mode"),
                        "reasoning_summary": res["claude_ai"].get("reasoning_summary", ""),
                        "review_required_mappings": res["claude_ai"].get("review_required_mappings", []),
                    }
                    if isinstance(res.get("claude_ai"), dict)
                    else None
                ),
            }

            return {
                "success": True,
                "file_id": file_id,
                "output_id": output_id,
                "filename": entry["display_name"],
                "target_template": tpl_id,
                "target_file": os.path.basename(out_path),
                "summary": safe_summary,
            }
        except Exception as e:
            return safe_error("process_journal", e, "Journal ingestion failed. Check the application log.")

    def process_bulk(
        self, file_ids, target_template="v45", output_dir_id=None, output_prefix=None, use_claude=True
    ):
        """Bulk processes up to 12 registered file_ids into a registered output_dir_id."""
        try:
            self._assert_trusted_origin()
            if not file_ids or not isinstance(file_ids, (list, tuple)):
                raise UserValidationError("Please select at least 1 file for bulk processing.")
            if len(file_ids) > MAX_BULK_FILES:
                raise UserValidationError(f"Bulk processing supports a maximum of {MAX_BULK_FILES} files per batch.")

            tpl_id = _validate_template_id(target_template)
            safe_prefix = sanitize_output_prefix(output_prefix)
            self._registry.resolve_output_dir(output_dir_id)

            results = []
            used_names = set()
            succeeded = 0
            failed = 0
            total_lines = 0
            total_debit = 0.0
            total_credit = 0.0

            for idx, fid in enumerate(file_ids, 1):
                entry = self._registry.resolve_source(fid, revalidate=True)
                stem = os.path.splitext(entry["display_name"])[0] or f"File_{idx}"
                base_candidate = f"{safe_prefix}_{stem}" if safe_prefix else f"{stem}_{tpl_id}"
                out_name = sanitize_output_filename(base_candidate, default_stem=f"File_{idx}")
                if out_name.lower() in used_names:
                    out_name = sanitize_output_filename(f"{os.path.splitext(out_name)[0]}_{idx}")
                used_names.add(out_name.lower())

                item_res = self.process_journal(
                    file_id=fid,
                    target_template=tpl_id,
                    output_dir_id=output_dir_id,
                    output_filename=out_name,
                    use_claude=use_claude,
                )
                results.append(item_res)
                if item_res.get("success"):
                    succeeded += 1
                    s = item_res.get("summary") or {}
                    total_lines += int(s.get("total_lines_written", 0))
                    total_debit += float(s.get("total_debit", 0.0))
                    total_credit += float(s.get("total_credit", 0.0))
                else:
                    failed += 1

            return {
                "success": failed == 0,
                "max_bulk_files": MAX_BULK_FILES,
                "total_files": len(file_ids),
                "succeeded": succeeded,
                "failed": failed,
                "template_version": tpl_id,
                "total_lines_written": total_lines,
                "total_debit": round(total_debit, 2),
                "total_credit": round(total_credit, 2),
                "variance": round(total_debit - total_credit, 2),
                "results": results,
            }
        except Exception as e:
            return safe_error("process_bulk", e, "Bulk ingestion failed. Check the application log.")

    # ------------------------------------------------------------------
    # AUTHORIZED POST-PROCESS OPENERS (F-06)
    # ------------------------------------------------------------------
    def open_in_explorer(self, target_id=None):
        """Opens Windows Explorer ONLY for an authorized app output_id or registered dir_id."""
        try:
            self._assert_trusted_origin()
            abs_p = self._registry.resolve_open_target(target_id)
            if os.path.isfile(abs_p):
                subprocess.Popen(["explorer", "/select,", abs_p])
            elif os.path.isdir(abs_p):
                os.startfile(abs_p)
            else:
                raise UserValidationError("Target location was not found.")
            return {"success": True}
        except Exception as e:
            return safe_error("open_in_explorer", e, "Unable to open location in Explorer.")

    def open_in_excel(self, target_id=None):
        """Opens ONLY a registered .xlsx output_id created by the current application."""
        try:
            self._assert_trusted_origin()
            if not isinstance(target_id, str) or not target_id.startswith("out_"):
                raise UserValidationError("Only generated Workday EIB output files can be opened.")
            abs_p = self._registry.resolve_open_target(target_id)
            if not abs_p.lower().endswith(".xlsx") or not os.path.isfile(abs_p):
                raise UserValidationError("Authorized .xlsx output file was not found.")
            os.startfile(abs_p)
            return {"success": True}
        except Exception as e:
            return safe_error("open_in_excel", e, "Unable to open workbook in Excel.")


def _attach_navigation_guard(window, api: DesktopApi) -> None:
    """
    F-05: Attaches a deny-by-default navigation policy to the pywebview WebView2 instance.
    Blocks remote http/https, javascript:, data:, blob:, and arbitrary file:// navigations.
    Opens explicit external https:// links in the OS default browser without the JS bridge.
    """
    def _handle_navigation(uri_str: str) -> bool:
        """Returns True if navigation is allowed, False if it must be cancelled."""
        allowed = is_allowed_navigation_url(
            uri_str,
            api._allowed_html_path,
            allowed_loopback_origin=api._allowed_loopback_origin,
        )
        if not allowed:
            logger.warning("event=webview_navigation_blocked scheme=%s", urllib.parse.urlparse(uri_str).scheme)
            # If user explicitly clicked an external HTTPS URL, open safely in system browser (no bridge)
            parsed = urllib.parse.urlparse(uri_str)
            if parsed.scheme.lower() == "https" and parsed.netloc:
                try:
                    webbrowser.open(uri_str)
                except Exception:
                    pass
        return allowed

    def _on_loaded():
        try:
            cur_url = window.get_current_url() or ""
            parsed = urllib.parse.urlparse(cur_url)
            if parsed.scheme == "http" and (parsed.hostname or "").lower() in ("127.0.0.1", "localhost") and parsed.port:
                api._allowed_loopback_origin = f"{parsed.scheme}://{parsed.hostname}:{parsed.port}"
            elif not _handle_navigation(cur_url):
                # Force return to trusted local app page if an unexpected URL ever loaded
                window.load_url(api._allowed_html_path)
        except Exception:
            pass

        # Attach native WebView2 NavigationStarting hook on Windows EdgeChromium when available
        try:
            native = getattr(window, "native", None)
            browser = getattr(native, "browser", None) if native is not None else None
            wv = getattr(browser, "webview", None) if browser is not None else None
            if wv is not None and not getattr(wv, "_eib_nav_guard_attached", False):
                def _on_nav_starting(sender, args):
                    try:
                        uri_str = str(args.Uri)
                        if not _handle_navigation(uri_str):
                            args.Cancel = True
                    except Exception:
                        args.Cancel = True

                wv.NavigationStarting += _on_nav_starting
                setattr(wv, "_eib_nav_guard_attached", True)
                logger.info("event=webview2_navigation_guard_attached")
        except Exception as exc:
            logger.warning("event=webview2_native_hook_unavailable exc_type=%s", type(exc).__name__)

    window.events.loaded += _on_loaded


def start_desktop_app():
    html_path = os.path.join(BASE_DIR, "frontend", "index.html")
    if not os.path.exists(html_path):
        html_path = os.path.abspath(os.path.join("frontend", "index.html"))

    # F-05: Restrictive pywebview runtime settings
    webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True
    webview.settings["ALLOW_DOWNLOADS"] = False
    webview.settings["ALLOW_FILE_URLS"] = False

    api = DesktopApi(allowed_html_path=html_path)
    window = webview.create_window(
        title="Workday Accounting Journal EIB Ingest Studio — Enterprise Desktop",
        url=html_path,
        width=1280,
        height=800,
        min_size=(820, 580),
        resizable=True,
        text_select=True,
        confirm_close=False,
        js_api=api,
    )
    api._window = window
    _attach_navigation_guard(window, api)

    icon_path = os.path.join(BASE_DIR, "assets", "workday_eib_studio.ico")
    if not os.path.exists(icon_path):
        icon_path = os.path.abspath(os.path.join("assets", "workday_eib_studio.ico"))
    resolved_icon = icon_path if os.path.exists(icon_path) else None

    # Serve local frontend via pywebview's isolated loopback HTTP server (no remote URLs, clean CSP)
    webview.start(debug=False, http_server=True, icon=resolved_icon)


if __name__ == "__main__":
    start_desktop_app()
