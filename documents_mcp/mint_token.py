"""Create or replace a secret. It goes to the clipboard, never the screen; only its hash is stored.

  python -m documents_mcp.mint_token                  the static bearer token
  python -m documents_mcp.mint_token --oauth-client   a client ID and secret, for apps that cannot register
"""

from __future__ import annotations

import secrets
import subprocess
import sys

from .auth import hash_token
from .oauth import sha256
from .windows import OAUTH_CLIENT, TOKEN, write_credential


def main() -> None:
    args = sys.argv[1:]
    if args not in ([], ["--oauth-client"]):
        sys.exit(__doc__)
    secret = secrets.token_urlsafe(48)
    # Clipboard first: if it fails, the old secret keeps working.
    subprocess.run(["clip.exe"], input=secret.encode("ascii"), check=True)
    if args:
        client_id = f"static_{secrets.token_urlsafe(9)}"
        write_credential(OAUTH_CLIENT, client_id, sha256(secret))
        print(f"Client ID: {client_id}\nThe client secret is on your clipboard.")
    else:
        write_credential(TOKEN, "bearer", hash_token(secret))
        print("The new bearer token is on your clipboard. Any earlier token stops working.")
    print("Paste it into your password manager, then copy something else to clear the clipboard.\n"
          "Then restart the server: Start-ScheduledTask -TaskName DocumentsMCP")


if __name__ == "__main__":
    main()
