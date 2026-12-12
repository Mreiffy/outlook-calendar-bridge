"""Apply public distribution metadata to a staged app, never to the source plist."""

import base64
import os
from pathlib import Path
import plistlib
import sys
from urllib.parse import urlsplit
from uuid import UUID


def configure(info, env):
    edition = env.get("BRIDGE_EDITION", "community")
    if edition not in ("community", "registered", "commercial"):
        raise ValueError("Choose community, registered, or commercial for BRIDGE_EDITION.")
    if edition == "community":
        if env.get("BRIDGE_CLIENT_ID"):
            raise ValueError("Choose the registered or commercial edition to use a Microsoft client ID.")
        return
    try:
        client = UUID(env.get("BRIDGE_CLIENT_ID", ""))
        if client.int == 0:
            raise ValueError
    except ValueError:
        raise ValueError("Set BRIDGE_CLIENT_ID to the public Microsoft Entra application ID.") from None
    info["BridgeClientID"] = str(client)
    info["CFBundleURLTypes"] = [{"CFBundleURLName": "Microsoft sign-in",
                                "CFBundleURLSchemes": ["msauth." + info["CFBundleIdentifier"]]}]
    if edition != "commercial":
        return
    if not env.get("DEVELOPER_ID") or not env.get("NOTARY_PROFILE"):
        raise ValueError("Commercial builds need Developer ID signing and a notarytool profile.")
    feed = urlsplit(env.get("BRIDGE_UPDATE_FEED", ""))
    if (feed.scheme != "https" or not feed.hostname or feed.username or feed.password
            or feed.query or feed.fragment or not feed.path.endswith(".xml")):
        raise ValueError("Set BRIDGE_UPDATE_FEED to the public HTTPS appcast URL.")
    public_key = env.get("BRIDGE_UPDATE_PUBLIC_KEY", "")
    if len(base64.b64decode(public_key, validate=True)) != 32:
        raise ValueError("Set BRIDGE_UPDATE_PUBLIC_KEY to the Sparkle Ed25519 public key.")
    info.update(SUFeedURL=feed.geturl(), SUPublicEDKey=public_key,
                SUEnableAutomaticChecks=False, SUAllowsAutomaticUpdates=True,
                SURequireSignedFeed=True)


if __name__ == "__main__":
    path = Path(sys.argv[1])
    info = plistlib.loads(path.read_bytes())
    try:
        configure(info, os.environ)
    except ValueError as error:
        sys.exit(str(error))
    path.write_bytes(plistlib.dumps(info))
