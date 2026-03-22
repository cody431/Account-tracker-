#!/usr/bin/env python3
"""
Secret Vault - Store a number and reveal it only after a designated time.

Usage:
  python secret_vault.py store   - Hide a number with a future reveal time
  python secret_vault.py reveal  - Reveal the number (only works after reveal time)
  python secret_vault.py status  - Check when the number will be revealed (no spoilers)
  python secret_vault.py delete  - Delete the vault and start fresh
"""

import sys
import json
import base64
import hashlib
from datetime import datetime
from pathlib import Path

VAULT_FILE = Path(__file__).parent / ".vault.json"


def _make_key(reveal_dt: datetime) -> str:
    return f"vault-secret-{reveal_dt.isoformat()}"


def _encrypt(value: str, key: str) -> str:
    """XOR cipher with SHA-256 key expansion, base64-encoded output."""
    key_bytes = hashlib.sha256(key.encode()).digest()
    value_bytes = value.encode()
    encrypted = bytes([v ^ key_bytes[i % len(key_bytes)] for i, v in enumerate(value_bytes)])
    return base64.b64encode(encrypted).decode()


def _decrypt(encrypted: str, key: str) -> str:
    """Reverse of _encrypt."""
    key_bytes = hashlib.sha256(key.encode()).digest()
    encrypted_bytes = base64.b64decode(encrypted.encode())
    decrypted = bytes([e ^ key_bytes[i % len(key_bytes)] for i, e in enumerate(encrypted_bytes)])
    return decrypted.decode()


def _parse_datetime(s: str) -> datetime:
    """Try multiple formats for user-supplied datetime."""
    formats = ["%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"]
    for fmt in formats:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ValueError(f"Cannot parse date: '{s}'")


def _fmt(dt: datetime) -> str:
    return dt.strftime("%B %d, %Y at %H:%M")


def _remaining_str(delta) -> str:
    total_seconds = int(delta.total_seconds())
    days, remainder = divmod(total_seconds, 86400)
    hours, remainder = divmod(remainder, 3600)
    minutes = remainder // 60
    parts = []
    if days:
        parts.append(f"{days}d")
    if hours:
        parts.append(f"{hours}h")
    parts.append(f"{minutes}m")
    return " ".join(parts)


# ---------------------------------------------------------------------------
# Commands
# ---------------------------------------------------------------------------

def store_secret():
    if VAULT_FILE.exists():
        existing = json.loads(VAULT_FILE.read_text())
        reveal_dt = datetime.fromisoformat(existing["reveal_at"])
        print(f"A secret is already stored (reveals on {_fmt(reveal_dt)}).")
        overwrite = input("Overwrite it? [y/N]: ").strip().lower()
        if overwrite != "y":
            print("Aborted.")
            sys.exit(0)

    print("=== Secret Vault: Hide a Number ===\n")

    number = input("Enter the number to hide: ").strip()
    if not number:
        print("Nothing entered. Aborted.")
        sys.exit(1)

    print("\nWhen should this number be revealed?")
    print("Formats accepted: YYYY-MM-DD HH:MM  or  YYYY-MM-DD")
    reveal_str = input("Reveal date/time: ").strip()

    try:
        reveal_dt = _parse_datetime(reveal_str)
    except ValueError as e:
        print(e)
        sys.exit(1)

    if reveal_dt <= datetime.now():
        print("Reveal time must be in the future.")
        sys.exit(1)

    hint = input("\nOptional hint to display while locked (press Enter to skip): ").strip()

    key = _make_key(reveal_dt)
    encrypted = _encrypt(number, key)

    vault_data = {
        "encrypted": encrypted,
        "reveal_at": reveal_dt.isoformat(),
        "stored_at": datetime.now().isoformat(),
        "hint": hint,
    }

    VAULT_FILE.write_text(json.dumps(vault_data, indent=2))

    print(f"\nNumber hidden. It will be revealed on {_fmt(reveal_dt)}.")
    print(f"Run `python secret_vault.py reveal` after that time to see it.")
    if hint:
        print(f"Hint saved: \"{hint}\"")


def reveal_secret():
    if not VAULT_FILE.exists():
        print("No secret stored. Run `python secret_vault.py store` first.")
        sys.exit(1)

    vault_data = json.loads(VAULT_FILE.read_text())
    reveal_dt = datetime.fromisoformat(vault_data["reveal_at"])
    now = datetime.now()

    if now < reveal_dt:
        delta = reveal_dt - now
        print(f"Not yet. Your number will be revealed in {_remaining_str(delta)}.")
        print(f"(on {_fmt(reveal_dt)})")
        if vault_data.get("hint"):
            print(f"\nHint: {vault_data['hint']}")
        sys.exit(0)

    key = _make_key(reveal_dt)
    number = _decrypt(vault_data["encrypted"], key)
    stored_dt = datetime.fromisoformat(vault_data["stored_at"])

    print("=" * 36)
    print("       YOUR HIDDEN NUMBER")
    print("=" * 36)
    print(f"\n        {number}\n")
    print("=" * 36)
    print(f"Stored:   {_fmt(stored_dt)}")
    print(f"Revealed: {_fmt(now)}")


def check_status():
    if not VAULT_FILE.exists():
        print("No secret stored.")
        sys.exit(0)

    vault_data = json.loads(VAULT_FILE.read_text())
    reveal_dt = datetime.fromisoformat(vault_data["reveal_at"])
    stored_dt = datetime.fromisoformat(vault_data["stored_at"])
    now = datetime.now()

    print("=== Vault Status ===")
    print(f"Stored on:  {_fmt(stored_dt)}")
    print(f"Reveals on: {_fmt(reveal_dt)}")

    if now >= reveal_dt:
        print("Status:     READY — run `python secret_vault.py reveal`")
    else:
        delta = reveal_dt - now
        print(f"Status:     Locked ({_remaining_str(delta)} remaining)")

    if vault_data.get("hint"):
        print(f"Hint:       {vault_data['hint']}")


def delete_vault():
    if not VAULT_FILE.exists():
        print("No vault to delete.")
        sys.exit(0)
    confirm = input("Delete the vault? This cannot be undone. [y/N]: ").strip().lower()
    if confirm == "y":
        VAULT_FILE.unlink()
        print("Vault deleted.")
    else:
        print("Aborted.")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

COMMANDS = {
    "store": store_secret,
    "reveal": reveal_secret,
    "status": check_status,
    "delete": delete_vault,
}

if __name__ == "__main__":
    if len(sys.argv) < 2 or sys.argv[1] not in COMMANDS:
        print(__doc__)
        sys.exit(1)
    COMMANDS[sys.argv[1]]()
