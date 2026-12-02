"""Use python -m outlook_mcp --help for commands."""

import argparse
from pathlib import Path
import sys

from .auth import AuthError, MicrosoftAuth
from .config import load_settings


def main() -> None:
    parser = argparse.ArgumentParser(description="Single-user Outlook MCP starter")
    parser.add_argument("command", choices=["login", "logout", "serve"])
    parser.add_argument("--config", type=Path, default=Path("config.json"), help="Path to non-secret configuration JSON")
    args = parser.parse_args()
    try:
        settings = load_settings(args.config)
        if args.command == "serve":
            from .server import create_server
            create_server(settings).run(transport="stdio")
        elif args.command == "login":
            print("Opening Microsoft sign-in in your browser. Select the intended mailbox account.", file=sys.stderr)
            MicrosoftAuth(settings).login()
            print("Signed in. You can now start the MCP server.", file=sys.stderr)
        else:
            MicrosoftAuth(settings).logout()
            print("Cleared this configuration's local sign-in. Microsoft app consent is unchanged.", file=sys.stderr)
    except (AuthError, ValueError) as error:
        print(str(error), file=sys.stderr)
        raise SystemExit(1) from None


if __name__ == "__main__":
    main()
