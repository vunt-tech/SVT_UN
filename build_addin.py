"""Build, package, install (replacing obsolete prototype), and verify SVT_UN.esriAddinX."""
import json
import os
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
PY_EXE = r"C:\Program Files\ArcGIS\Pro\bin\Python\envs\arcgispro-py3\python.exe"
DIST_DIR = os.path.join(ROOT, "dist")
ADDIN_NAME = "SVT_UN.esriAddinX"
DIST_ADDIN = os.path.join(DIST_DIR, ADDIN_NAME)
INSTALL_DIR = os.path.join(os.path.expanduser("~"), "Documents", "ArcGIS", "AddIns", "ArcGISPro")
INSTALLED_ADDIN = os.path.join(INSTALL_DIR, ADDIN_NAME)
OBSOLETE_ADDIN = os.path.join(INSTALL_DIR, "EVN.GridSync.UN.esriAddinX")


def run(cmd, cwd=ROOT):
    print(f">> {' '.join(cmd)}")
    res = subprocess.run(cmd, cwd=cwd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if res.stdout:
        print(res.stdout.strip())
    if res.stderr:
        print(res.stderr.strip(), file=sys.stderr)
    if res.returncode != 0:
        sys.exit(res.returncode)


def main():
    # 1. Generate 16 Ribbon icons
    run([PY_EXE, os.path.join(ROOT, "generate_icons.py")])

    # 2. Build Release DLL via Visual Studio Solution
    run(["dotnet", "build", os.path.join(ROOT, "SVT_UN.sln"), "-c", "Release"])

    dll_path = os.path.join(ROOT, "bin", "Release", "SVT_UN.dll")
    pdb_path = os.path.join(ROOT, "bin", "Release", "SVT_UN.pdb")
    daml_path = os.path.join(ROOT, "Config.daml")
    py_root = os.path.join(ROOT, "python")
    if not os.path.exists(dll_path):
        raise FileNotFoundError(f"Built DLL missing: {dll_path}")

    # 3. Package self-contained .esriAddinX (Config.daml + Images/ + DarkImages/ + Install/**)
    os.makedirs(DIST_DIR, exist_ok=True)
    if os.path.exists(DIST_ADDIN):
        os.remove(DIST_ADDIN)
    img_root = os.path.join(ROOT, "Images")
    img_files = sorted(fn for fn in os.listdir(img_root) if fn.lower().endswith(".png"))
    with zipfile.ZipFile(DIST_ADDIN, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.write(daml_path, "Config.daml")
        z.write(dll_path, "Install/SVT_UN.dll")
        if os.path.exists(pdb_path):
            z.write(pdb_path, "Install/SVT_UN.pdb")
        for fn in img_files:
            full_img = os.path.join(img_root, fn)
            z.write(full_img, f"Images/{fn}")
            z.write(full_img, f"DarkImages/{fn}")
            z.write(full_img, f"Install/Images/{fn}")
            z.write(full_img, f"Install/DarkImages/{fn}")
        for dirpath, dirnames, filenames in os.walk(py_root):
            dirnames[:] = [d for d in dirnames if d not in ("__pycache__", ".pytest_cache")]
            for fn in sorted(filenames):
                if fn.endswith((".pyc", ".pyo")):
                    continue
                full = os.path.join(dirpath, fn)
                rel = os.path.relpath(full, py_root).replace("\\", "/")
                z.write(full, f"Install/python/{rel}")
    print(f"[OK] Packaged: {DIST_ADDIN} ({os.path.getsize(DIST_ADDIN):,} bytes)")

    # 4. Install to ArcGIS Pro AddIns folder & remove obsolete EVN.GridSync.UN prototype
    os.makedirs(INSTALL_DIR, exist_ok=True)
    shutil.copy2(DIST_ADDIN, INSTALLED_ADDIN)
    print(f"[OK] Installed: {INSTALLED_ADDIN} ({os.path.getsize(INSTALLED_ADDIN):,} bytes)")
    if os.path.exists(OBSOLETE_ADDIN):
        os.remove(OBSOLETE_ADDIN)
        print(f"[OK] Removed obsolete prototype Add-in: {OBSOLETE_ADDIN}")

    # 5. Automated ZIP + XML + icon + embedded Python CLI smoke verification
    with zipfile.ZipFile(INSTALLED_ADDIN, "r") as z:
        names = z.namelist()
        assert "Config.daml" in names, "Missing Config.daml"
        assert "Install/SVT_UN.dll" in names, "Missing Install/SVT_UN.dll"
        assert "Install/python/cli.py" in names, "Missing Install/python/cli.py"
        py_entries = [n for n in names if n.startswith("Install/python/") and n.endswith(".py")]
        print(f"[OK] Embedded Python files ({len(py_entries)}): {py_entries}")
        daml_text = z.read("Config.daml").decode("utf-8")
        ET.fromstring(daml_text)
        print("[OK] Config.daml XML valid")

    assert "SVT_UN_Tab" not in daml_text, "Dedicated SVT_UN Ribbon tab must stay removed (single Add-In button)"
    assert "SVT_UN_OpenPaneBtn" in daml_text and 'appearsOnAddInTab="true"' in daml_text, (
        "Config.daml must expose single SVT_UN_OpenPaneBtn on the built-in Add-In tab"
    )
    assert "pack://application:,,,/SVT_UN;component/" not in daml_text, (
        "Config.daml must use relative Images/*.png paths (not pack://) while autoLoad='false'"
    )
    uris = sorted(set(re.findall(r"(Images/[^\"<\s]+\.png)", daml_text)))
    assert len(uris) >= 2, f"Expected >= 2 icon URIs, found {len(uris)}"
    zip_set = set(names)
    for u in uris:
        full = os.path.join(ROOT, u.replace("/", os.sep))
        assert os.path.exists(full), f"Missing icon referenced by Config.daml: {full}"
        fn = os.path.basename(u)
        for prefix in ("Images", "DarkImages", "Install/Images", "Install/DarkImages"):
            entry = f"{prefix}/{fn}"
            assert entry in zip_set, f"Missing packaged icon in .esriAddinX: {entry}"
    print(f"[OK] All {len(uris)} icon URIs verified on disk & inside .esriAddinX (Images/ + DarkImages/)")

    # Smoke test CLI JSON-Lines output
    smoke = subprocess.run(
        [PY_EXE, os.path.join(py_root, "cli.py"), "version"],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert smoke.returncode == 0, f"CLI smoke failed: {smoke.stderr}"
    last = [ln for ln in smoke.stdout.splitlines() if ln.strip()][-1]
    parsed = json.loads(last)
    assert parsed["type"] == "result" and parsed["data"]["version"] == "1.2.4"
    print(f"[OK] Embedded CLI smoke test PASS (v{parsed['data']['version']})")
    print("\n=== BUILD & INSTALL SUCCESS ===")


if __name__ == "__main__":
    main()
