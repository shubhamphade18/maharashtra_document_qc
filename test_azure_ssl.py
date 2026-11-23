#!/usr/bin/env python3
"""TLS validation only. Does not submit documents or expose credentials."""
from __future__ import annotations
import os
from pathlib import Path
from urllib.parse import urlsplit
from dotenv import load_dotenv
HERE = Path(__file__).resolve().parent
load_dotenv(HERE / '.env', override=False)
from ssl_trust import configure_ssl_trust, httpx_verify


def main() -> int:
    try:
        print('Certificate trust:', configure_ssl_trust())
        endpoint = os.getenv('AZURE_OPENAI_ENDPOINT', '').strip()
        if not endpoint or 'YOUR-RESOURCE' in endpoint:
            print('Enter AZURE_OPENAI_ENDPOINT in .env before this test.')
            return 2
        parsed = urlsplit(endpoint)
        if parsed.scheme != 'https' or not parsed.hostname:
            print('AZURE_OPENAI_ENDPOINT must be a valid HTTPS address.')
            return 2
        import httpx  # After SSL trust environment has been established.
        with httpx.Client(verify=httpx_verify(), timeout=25, follow_redirects=False) as client:
            # A 401, 403, 404 or 405 is acceptable: it means TLS worked.
            resp = client.get(endpoint.rstrip('/') + '/openai/deployments')
            print('PASS: HTTPS/TLS connection established; HTTP status:', resp.status_code)
        return 0
    except Exception as exc:
        print('FAIL: TLS/connection check; exception:', type(exc).__name__)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
