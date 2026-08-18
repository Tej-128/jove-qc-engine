# setup.py
# ============================================================
# JoVE QC Engine — One-click team setup.
# Reads team_config.txt, installs packages, sets env vars.
# Run via setup.bat (double-click) or: python setup.py
# ============================================================

import os
import subprocess
import sys
import winreg
from pathlib import Path

HERE   = Path(__file__).parent
CONFIG = HERE / "team_config.txt"

REQUIRED_PACKAGES = ["anthropic", "python-docx", "lxml"]

GREEN  = "\033[92m"
RED    = "\033[91m"
YELLOW = "\033[93m"
RESET  = "\033[0m"
BOLD   = "\033[1m"

def banner(text):
    print(f"\n{BOLD}{'='*60}{RESET}")
    print(f"{BOLD}  {text}{RESET}")
    print(f"{BOLD}{'='*60}{RESET}\n")

def ok(text):   print(f"  {GREEN}✓{RESET}  {text}")
def fail(text): print(f"  {RED}✗{RESET}  {text}")
def warn(text): print(f"  {YELLOW}!{RESET}  {text}")
def info(text): print(f"     {text}")

# ----------------------------------------------------------
# 1. Read team_config.txt
# ----------------------------------------------------------
def read_config() -> dict:
    if not CONFIG.exists():
        fail(f"team_config.txt not found at {CONFIG}")
        fail("Contact your admin — they need to share the configured folder.")
        sys.exit(1)

    cfg = {}
    for line in CONFIG.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        if "=" in line:
            k, _, v = line.partition("=")
            cfg[k.strip()] = v.strip()
    return cfg

# ----------------------------------------------------------
# 2. Validate config values
# ----------------------------------------------------------
def validate(cfg: dict) -> bool:
    valid = True

    api_key = cfg.get("ANTHROPIC_API_KEY", "")
    if not api_key or "REPLACE" in api_key:
        fail("ANTHROPIC_API_KEY is not set in team_config.txt")
        info("Contact your admin to get the API key filled in.")
        valid = False
    else:
        ok("ANTHROPIC_API_KEY found")

    db_path = cfg.get("QC_TELEMETRY_DB", "")
    if not db_path or "SERVERNAME" in db_path:
        fail("QC_TELEMETRY_DB is not set in team_config.txt")
        info("Contact your admin to fill in the shared database path.")
        valid = False
    else:
        ok(f"QC_TELEMETRY_DB → {db_path}")
        # Check if the path is reachable
        db_dir = Path(db_path).parent
        if not db_dir.exists():
            warn(f"Shared folder not reachable yet: {db_dir}")
            info("Make sure you are connected to the network / VPN.")
            info("The path will work once the shared folder is accessible.")

    return valid

# ----------------------------------------------------------
# 3. Install Python packages
# ----------------------------------------------------------
def install_packages():
    print(f"\n  Installing required Python packages...")
    for pkg in REQUIRED_PACKAGES:
        result = subprocess.run(
            [sys.executable, "-m", "pip", "install", pkg, "--quiet"],
            capture_output=True, text=True
        )
        if result.returncode == 0:
            ok(f"{pkg}")
        else:
            fail(f"{pkg} — {result.stderr.strip()[:120]}")

# ----------------------------------------------------------
# 4. Set Windows environment variables permanently (user scope)
# ----------------------------------------------------------
def set_env_var(name: str, value: str):
    """Write to HKCU\Environment so it persists across terminals."""
    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            "Environment",
            0,
            winreg.KEY_SET_VALUE
        )
        winreg.SetValueEx(key, name, 0, winreg.REG_EXPAND_SZ, value)
        winreg.CloseKey(key)
        # Broadcast WM_SETTINGCHANGE so open terminals pick it up
        import ctypes
        ctypes.windll.user32.SendMessageTimeoutW(
            0xFFFF, 0x001A, 0, "Environment", 0x0002, 1000, None
        )
        return True
    except Exception as e:
        return False

def apply_env_vars(cfg: dict):
    print(f"\n  Setting environment variables permanently...")
    vars_to_set = {
        "ANTHROPIC_API_KEY": cfg.get("ANTHROPIC_API_KEY", ""),
        "QC_TELEMETRY_DB":   cfg.get("QC_TELEMETRY_DB", ""),
        "QC_LLM_MODEL":      cfg.get("QC_LLM_MODEL", "claude-sonnet-4-6"),
    }
    for name, value in vars_to_set.items():
        if not value:
            continue
        success = set_env_var(name, value)
        if success:
            ok(f"{name} set")
        else:
            fail(f"Could not set {name} — try running as Administrator")

# ----------------------------------------------------------
# 5. Verify the agent layer loads cleanly
# ----------------------------------------------------------
def verify_agent():
    print(f"\n  Verifying agent layer...")
    agent_dir = str(HERE / "agent")
    sys.path.insert(0, agent_dir)

    try:
        # Set env vars in THIS process so the import works immediately
        # (the registry write takes effect in NEW processes)
        from pathlib import Path as _P
        config = read_config()
        os.environ["ANTHROPIC_API_KEY"] = config.get("ANTHROPIC_API_KEY", "")
        os.environ["QC_TELEMETRY_DB"]   = config.get("QC_TELEMETRY_DB", "")
        os.environ["QC_LLM_MODEL"]      = config.get("QC_LLM_MODEL", "claude-sonnet-4-6")

        from telemetry import init_db, get_db_path
        init_db()
        ok(f"Telemetry DB ready → {get_db_path()}")
    except Exception as e:
        fail(f"Agent layer error: {e}")
        return

    try:
        from rule_loader import get_core_rule_ids
        rules = get_core_rule_ids()
        ok(f"Rule library loaded — {len(rules)} core rules")
    except Exception as e:
        fail(f"Rule library error: {e}")

    try:
        import anthropic
        ok(f"anthropic package ready (v{anthropic.__version__})")
    except Exception as e:
        fail(f"anthropic import failed: {e}")

# ----------------------------------------------------------
# MAIN
# ----------------------------------------------------------
def main():
    banner("JoVE QC Engine — Team Setup")

    if sys.platform != "win32":
        fail("This setup script is for Windows only.")
        sys.exit(1)

    print("  Reading team_config.txt...")
    cfg = read_config()

    print("\n  Validating configuration...")
    config_ok = validate(cfg)
    if not config_ok:
        print(f"\n{RED}  Setup cannot continue — fix team_config.txt first.{RESET}")
        input("\n  Press Enter to close...")
        sys.exit(1)

    install_packages()
    apply_env_vars(cfg)
    verify_agent()

    print(f"\n{GREEN}{BOLD}  ✓ Setup complete!{RESET}")
    print(f"\n  You're ready to run the QC engine.")
    print(f"  Run: python run_master_engine.py")
    print()
    input("  Press Enter to close...")

if __name__ == "__main__":
    main()
