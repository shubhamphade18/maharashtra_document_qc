#!/usr/bin/env python3
"""Trusted corporate CA configuration for all outbound HTTPS calls.

Never disables certificate verification. Include public roots AND corporate root
and any necessary intermediate CA certificates in the PEM trust bundle.
"""
from __future__ import annotations
import os
import ssl
from pathlib import Path


def configure_ssl_trust() -> str:
    raw = os.getenv('CORPORATE_CA_BUNDLE', '').strip().strip('"').strip("'")
    if not raw:
        return 'OS/Python default certificate trust'
    path = Path(os.path.expandvars(raw)).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f'CORPORATE_CA_BUNDLE certificate file not found: {path}')
    if path.suffix.lower() not in {'.pem', '.crt', '.cer'}:
        raise ValueError('CORPORATE_CA_BUNDLE must be PEM-encoded (.pem/.crt/.cer)')
    # A DER .cer file will fail validation here; convert DER to PEM first.
    try:
        ssl.create_default_context(cafile=str(path))
    except ssl.SSLError as exc:
        raise ValueError(f'CA bundle is not a valid PEM certificate bundle: {path}') from exc
    os.environ['REQUESTS_CA_BUNDLE'] = str(path)
    os.environ['CURL_CA_BUNDLE'] = str(path)
    os.environ['SSL_CERT_FILE'] = str(path)
    return f'Custom trusted CA bundle: {path}'


def httpx_verify():
    """Explicit verification for OpenAI/httpx; no verify=False path."""
    raw = os.getenv('CORPORATE_CA_BUNDLE', '').strip().strip('"').strip("'")
    return str(Path(os.path.expandvars(raw)).expanduser().resolve()) if raw else True
