from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Callable

def resolve_verapdf() -> Path:
    tools = get_tools_dir()
    if tools:
        bundled = tools / "verapdf" / "verapdf.bat"
        if bundled.exists():
            return bundled

    # Generic fallbacks (no hardcoded username)
    candidates = [
        Path.home() / "verapdf" / "verapdf.bat",
        Path(shutil.which("verapdf.bat") or ""),
        Path(shutil.which("verapdf") or ""),
    ]
    for c in candidates:
        if str(c) and c.exists():
            return c

    raise FileNotFoundError(
        "verapdf.bat not found. Make sure tools\\verapdf is bundled or veraPDF is installed."
    )


def get_tools_dir() -> Path | None:
    """Return bundled tools dir when running from PyInstaller or local tools/."""
    if getattr(sys, "frozen", False):
        base = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
        for cand in (base / "tools", Path(sys.executable).parent / "tools"):
            if cand.exists():
                return cand
        return None
    cand = Path(__file__).parent / "tools"
    return cand if cand.exists() else None


def resolve_npx() -> Path:
    tools = get_tools_dir()
    if tools:
        bundled = tools / "node" / "npx.cmd"
        if bundled.exists():
            return bundled
    for name in ("npx.cmd", "npx"):
        found = shutil.which(name)
        if found:
            return Path(found)
    raise FileNotFoundError("npx not found. Install Node.js or bundle tools\\node\\npx.cmd.")


def resolve_verapdf() -> Path:
    tools = get_tools_dir()
    if tools:
        bundled = tools / "verapdf" / "verapdf.bat"
        if bundled.exists():
            return bundled

    candidates = [
        DEFAULT_VERAPDF_DIR / "verapdf.bat",
        Path(shutil.which("verapdf.bat") or ""),
        Path(shutil.which("verapdf") or ""),
    ]
    for c in candidates:
        if str(c) and c.exists():
            return c
    raise FileNotFoundError(
        "verapdf.bat not found. Check please!."
    )


def build_env(npx_path: Path) -> dict[str, str]:
    """Build env with bundled JRE + node dir on PATH when available."""
    env = os.environ.copy()
    extra_paths: list[str] = []

    tools = get_tools_dir()
    if tools:
        jre = tools / "jre"
        if (jre / "bin" / "java.exe").exists():
            env["JAVA_HOME"] = str(jre)
            extra_paths.append(str(jre / "bin"))

    node_dir = npx_path.parent
    if node_dir.exists():
        extra_paths.append(str(node_dir))

    if extra_paths:
        env["PATH"] = os.pathsep.join(extra_paths) + os.pathsep + env.get("PATH", "")
    return env


def ensure_pdf(input_file: Path, work_dir: Path, log: Callable[[str], None] = print) -> Path:
    suffix = input_file.suffix.lower()
    if suffix == ".pdf":
        return input_file

    if suffix in (".doc", ".docx"):
        try:
            import win32com.client  # pywin32
        except ImportError as exc:
            raise RuntimeError("pywin32 is required. Run: pip install pywin32") from exc

        out_pdf = work_dir / (input_file.stem + ".pdf")
        log(f"📄 Converting Word to PDF: {input_file.name}")
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        try:
            doc = word.Documents.Open(str(input_file.resolve()))
            doc.SaveAs(str(out_pdf.resolve()), FileFormat=17)  # wdFormatPDF
            doc.Close(False)
        finally:
            word.Quit()
        if not out_pdf.exists():
            raise RuntimeError(f"Word did not produce PDF: {out_pdf}")
        return out_pdf

    raise ValueError(f"Unsupported file type: {input_file.suffix}")


def _run(cmd: list[str], cwd: str | None = None, env: dict | None = None):
    """Run command on Windows; wrap .bat/.cmd with cmd /c and hide console window."""
    full = cmd
    if Path(cmd[0]).suffix.lower() in (".bat", ".cmd"):
        full = ["cmd", "/c"] + cmd

    creationflags = 0
    if sys.platform == "win32" and hasattr(subprocess, "CREATE_NO_WINDOW"):
        creationflags = subprocess.CREATE_NO_WINDOW

    return subprocess.run(
        full,
        cwd=cwd,
        env=env,
        stdin=subprocess.DEVNULL,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
        creationflags=creationflags,
    )


def _parse_json_loose(text: str):
    text = text.strip()
    if not text:
        return None
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass
    for s_ch, e_ch in (("{", "}"), ("[", "]")):
        s, e = text.rfind(s_ch), text.rfind(e_ch)
        if s != -1 and e > s:
            try:
                return json.loads(text[s : e + 1])
            except json.JSONDecodeError:
                pass
    return None


def _extract_verapdf(data) -> tuple[bool | None, list[str]]:
    if isinstance(data, list) and data:
        data = data[0]
    if not isinstance(data, dict):
        return None, []
    jobs = data.get("report", data).get("jobs", [])
    if not jobs:
        return None, []
    vr_list = jobs[0].get("validationResult", [])
    if not vr_list:
        return None, []
    vr = vr_list[0]
    compliant = vr.get("compliant", vr.get("isCompliant"))
    failed: list[str] = []
    for rs in vr.get("details", {}).get("ruleSummaries", []) or []:
        if rs.get("ruleStatus") == "FAILED" or rs.get("failedChecks", 0) > 0:
            failed.append(
                f"{rs.get('specification','')} {rs.get('clause','')}-{rs.get('testNumber','')}".strip()
            )
    return compliant, failed


def convert_and_verify(
    input_file: Path,
    output_file: Path,
    part: int = 2,
    log: Callable[[str], None] = print,
) -> dict:
    """
    Convert input (PDF/Word) to PDF/A-{part}b and verify with veraPDF.
    Returns a dict with keys: success, compliant, output_pdf, failed_rules, ...
    """
    input_file = Path(input_file)
    output_file = Path(output_file)

    if not input_file.exists():
        raise FileNotFoundError(f"Input not found: {input_file}")

    npx_path = resolve_npx()
    verapdf_path = resolve_verapdf()
    env = build_env(npx_path)

    output_file.parent.mkdir(parents=True, exist_ok=True)
    pdf_input = ensure_pdf(input_file, output_file.parent, log=log)

    # 1) Convert with fynepdf-pdfa
    conv_cmd = [
        str(npx_path),
        "--yes",
        "fynepdf-pdfa",
        str(pdf_input.resolve()),
        str(output_file.resolve()),
        "--part",
        str(part),
    ]
    log(f"🔄 Converting {input_file.name} -> PDF/A-{part}b ...")
    conv_res = _run(conv_cmd, cwd=str(npx_path.parent), env=env)

    conv_json = _parse_json_loose(conv_res.stdout)
    if conv_json is not None:
        log(f"   fynepdf-pdfa: {json.dumps(conv_json, ensure_ascii=False)}")
    elif conv_res.stdout.strip():
        log(f"   fynepdf-pdfa stdout: {conv_res.stdout.strip()[:400]}")
    if conv_res.stderr.strip():
        log(f"   fynepdf-pdfa stderr: {conv_res.stderr.strip()[:400]}")

    if conv_res.returncode != 0 or not output_file.exists():
        raise RuntimeError(
            f"Conversion failed (rc={conv_res.returncode}).\n"
            f"stdout: {conv_res.stdout[:600]}\nstderr: {conv_res.stderr[:600]}"
        )

    # 2) Verify with veraPDF
    flavour = f"{part}b"
    verify_cmd = [
        str(verapdf_path),
        "--flavour",
        flavour,
        "--format",
        "json",
        str(output_file.resolve()),
    ]
    log(f"🔍 Verifying with veraPDF ({flavour}) ...")
    v_res = _run(verify_cmd, cwd=str(verapdf_path.parent), env=env)

    vdata = _parse_json_loose(v_res.stdout)
    compliant, failed = _extract_verapdf(vdata)

    # Fallback to return code if JSON couldn't be parsed:
    # veraPDF: 0 = compliant, 1 = not compliant, 2 = error
    if compliant is None and v_res.returncode in (0, 1):
        compliant = v_res.returncode == 0

    if compliant:
        log(f"✅ PASS: {output_file.name} is compliant PDF/A-{flavour}")
    else:
        log(f"❌ FAIL: {output_file.name} is NOT compliant PDF/A-{flavour}")
        if failed:
            log("   Failed rules: " + ", ".join(failed[:20]))

    return {
        "success": True,
        "compliant": bool(compliant),
        "input_file": str(input_file),
        "input_pdf": str(pdf_input),
        "output_pdf": str(output_file),
        "part": part,
        "flavour": flavour,
        "fynepdf": conv_json or conv_res.stdout.strip(),
        "failed_rules": failed,
        "verapdf_returncode": v_res.returncode,
    }