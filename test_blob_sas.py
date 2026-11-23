#!/usr/bin/env python3
"""Optional authenticated Blob upload + read-SAS URL + cleanup smoke test.

Requires .env. Tests only a generated color square (no customer documents).
Never prints the SAS token or access key. TLS verification always enabled.
"""
from __future__ import annotations
import io
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from dotenv import load_dotenv
from PIL import Image

HERE = Path(__file__).resolve().parent
load_dotenv(HERE / '.env', override=False)
from ssl_trust import configure_ssl_trust, httpx_verify


def main() -> int:
    from blob_sas_transport import BlobSASTransport
    try:
        print('Certificate trust:', configure_ssl_trust())
        if not os.getenv('AZURE_CONTAINER_NAME'):
            print('FAIL: AZURE_CONTAINER_NAME missing')
            return 2
        with TemporaryDirectory(prefix='mh_blob_probe_') as temp:
            root = Path(temp)
            image = root / 'test.jpg'
            Image.new('RGB', (64, 64), (241, 246, 252)).save(image, 'JPEG')
            blob = BlobSASTransport(root, expiry_hours=1)
            try:
                url = blob.url_for(image)
                if not url.startswith('https://') or 'sig=' not in url or 'sp=r' not in url:
                    raise ValueError('Unexpected SAS URL format')
                import httpx
                with httpx.Client(verify=httpx_verify(), timeout=30.0, follow_redirects=False) as client:
                    response = client.get(url)
                    if response.status_code != 200:
                        raise RuntimeError(f'SAS GET failed: HTTP {response.status_code}')
                    if not response.content.startswith(b'\xff\xd8\xff'):
                        raise ValueError('SAS URL did not return JPEG bytes')
                print('PASS: Blob upload, SAS generation, authenticated GET (HTTP 200)')
            finally:
                count = blob.cleanup()
                print('PASS: Temporary test blob cleanup:', count, 'blob(s)')
        print('NOTE: Azure OpenAI must also be able to reach the Blob HTTPS address.')
        return 0
    except Exception as exc:
        # Never interpolate exc: some exceptions contain SAS URLs.
        print('FAIL: Blob SAS connectivity stage; exception type:', type(exc).__name__)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
