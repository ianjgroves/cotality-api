"""
Small endpoint test harness for exploring additional Cotality/CoreLogic APIs.

Current presets:
- report/getvaluationreport
- valuation/getvaluationbypolicynumber

Usage examples:
    python CoreLogic_EndpointExplorer.py report/getvaluationreport --valuation-id 14571582
    python CoreLogic_EndpointExplorer.py valuation/getvaluationbypolicynumber --policy-number ABC123
    python CoreLogic_EndpointExplorer.py report/getvaluationreport --valuation-id 14571582 --payload-json "{\"ReportType\":1}"
    python CoreLogic_EndpointExplorer.py custom --endpoint-path /api/Report/GetValuationReport --payload-json "{\"ValuationID\":14571582}"
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Tuple

import requests


COMPANY_ID = os.getenv("MSB_COMPANY_ID", "b471b9e4-42cb-4328-b803-89c33f081919")
LOGON = os.getenv("MSB_LOGON", "stemplecritesELuser")
PASSWORD = os.getenv("MSB_PASSWORD", "StempleCrites~24")

ADMIN_BASE_URL = os.getenv(
    "MSB_ADMIN_BASE_URL",
    "https://celad.msbcommercial.com/Admin1.3.API.Host",
)
VALUATION_BASE_URL = os.getenv(
    "MSB_VALUATION_BASE_URL",
    "https://celad.msbcommercial.com/Valuation1.3.API.Host",
)

TOKEN_URL = os.getenv(
    "MSB_TOKEN_URL",
    f"{ADMIN_BASE_URL}/api/Security/LogOnUserAndGetSecurityToken",
)
OUT_DIR = os.getenv("MSB_OUT_DIR", "valuation_outputs")

HEADERS_JSON = {"Content-Type": "application/json", "Accept": "application/json"}

PRESET_ENDPOINTS = {
    "report/getvaluationreport": "/api/Report/GetValuationReport",
    "valuation/getvaluationbypolicynumber": "/api/Valuation/GetValuationByPolicyNumber",
}


def get_security_token() -> str:
    payload = {"Logon": LOGON, "CompanyID": COMPANY_ID, "Password": PASSWORD}
    resp = requests.post(TOKEN_URL, json=payload, timeout=60)
    try:
        data = resp.json()
    except Exception:
        raise RuntimeError(f"Login failed ({resp.status_code}): non-JSON response -> {resp.text[:500]}")

    if resp.status_code == 200 and data.get("IsValid"):
        token = data.get("SecurityToken")
        if token:
            return token
    raise RuntimeError(f"Login failed ({resp.status_code}): {data}")


def build_output_dir() -> Path:
    path = Path(OUT_DIR) / "endpoint_explorer"
    path.mkdir(parents=True, exist_ok=True)
    return path


def parse_payload_json(text: str | None) -> Dict[str, Any]:
    if not text:
        return {}
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"--payload-json is not valid JSON: {exc}") from exc
    if not isinstance(data, dict):
        raise RuntimeError("--payload-json must decode to a JSON object.")
    return data


def resolve_endpoint_path(args: argparse.Namespace) -> str:
    if args.endpoint == "custom":
        if not args.endpoint_path:
            raise RuntimeError("custom endpoint requires --endpoint-path")
        return args.endpoint_path

    if args.endpoint not in PRESET_ENDPOINTS:
        raise RuntimeError(f"Unknown endpoint preset: {args.endpoint}")
    return PRESET_ENDPOINTS[args.endpoint]


def build_payload(args: argparse.Namespace, token: str) -> Dict[str, Any]:
    payload: Dict[str, Any] = {
        "CompanyID": COMPANY_ID,
        "Logon": LOGON,
        "SecurityToken": token,
    }

    if args.endpoint == "report/getvaluationreport":
        if args.valuation_id is None:
            raise RuntimeError("report/getvaluationreport requires --valuation-id")
        payload["ValuationID"] = int(args.valuation_id)
    elif args.endpoint == "valuation/getvaluationbypolicynumber":
        if not args.policy_number:
            raise RuntimeError("valuation/getvaluationbypolicynumber requires --policy-number")
        payload["PolicyNumber"] = args.policy_number

    payload.update(parse_payload_json(args.payload_json))
    return payload


def call_endpoint(url: str, payload: Dict[str, Any]) -> Tuple[int, Any, str]:
    resp = requests.post(url, headers=HEADERS_JSON, json=payload, timeout=180)
    raw_text = resp.text
    try:
        body = resp.json()
    except Exception:
        body = {"_non_json_response": raw_text}
    return resp.status_code, body, raw_text


def write_debug_files(
    endpoint_label: str,
    url: str,
    payload: Dict[str, Any],
    status_code: int,
    body: Any,
    raw_text: str,
) -> Tuple[Path, Path]:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_label = endpoint_label.replace("/", "_").replace("\\", "_")
    out_dir = build_output_dir()

    req_path = out_dir / f"{safe_label}_request_{stamp}.json"
    resp_path = out_dir / f"{safe_label}_response_{stamp}.json"

    req_path.write_text(
        json.dumps({"url": url, "payload": payload}, indent=2),
        encoding="utf-8",
    )
    resp_path.write_text(
        json.dumps(
            {
                "url": url,
                "status_code": status_code,
                "body": body,
                "raw_text": raw_text if isinstance(body, dict) and "_non_json_response" in body else None,
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    return req_path, resp_path


def try_write_report_file(
    endpoint_label: str,
    body: Any,
) -> Path | None:
    if not isinstance(body, dict):
        return None

    report_b64 = body.get("ValuationReport")
    if not isinstance(report_b64, str) or report_b64.strip() == "":
        return None

    try:
        report_bytes = base64.b64decode(report_b64, validate=True)
    except Exception:
        return None

    if not report_bytes.startswith(b"%PDF"):
        return None

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_label = endpoint_label.replace("/", "_").replace("\\", "_")
    out_dir = build_output_dir()
    pdf_path = out_dir / f"{safe_label}_{stamp}.pdf"
    pdf_path.write_bytes(report_bytes)
    return pdf_path


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Explore selected Cotality valuation/report endpoints.")
    parser.add_argument(
        "endpoint",
        choices=sorted(list(PRESET_ENDPOINTS.keys()) + ["custom"]),
        help="Preset endpoint name, or custom.",
    )
    parser.add_argument("--valuation-id", type=int, help="Valuation ID for report/getvaluationreport.")
    parser.add_argument("--policy-number", help="Policy number for valuation/getvaluationbypolicynumber.")
    parser.add_argument("--endpoint-path", help="Custom endpoint path, for example /api/Report/GetValuationReport.")
    parser.add_argument(
        "--payload-json",
        help="Extra JSON object to merge into the payload. Useful for trying undocumented fields.",
    )
    parser.add_argument(
        "--base-url",
        default=VALUATION_BASE_URL,
        help="Base URL to use. Defaults to MSB_VALUATION_BASE_URL / Valuation host.",
    )
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    try:
        endpoint_path = resolve_endpoint_path(args)
        token = get_security_token()
        payload = build_payload(args, token)
        url = f"{args.base_url.rstrip('/')}/{endpoint_path.lstrip('/')}"
        status_code, body, raw_text = call_endpoint(url, payload)
        req_path, resp_path = write_debug_files(args.endpoint, url, payload, status_code, body, raw_text)
        report_path = try_write_report_file(args.endpoint, body)

        print(f"Endpoint: {args.endpoint}")
        print(f"URL: {url}")
        print(f"Status: {status_code}")
        print(f"Request saved: {req_path}")
        print(f"Response saved: {resp_path}")
        if report_path is not None:
            print(f"Report file saved: {report_path}")

        if isinstance(body, dict):
            top_keys = sorted(body.keys())
            print(f"Top-level keys: {top_keys}")
            if "Status" in body:
                print(f"API Status: {body.get('Status')}")
            if "Message" in body:
                print(f"API Message: {body.get('Message')}")
            if "ResultMessage" in body:
                print(f"API ResultMessage: {body.get('ResultMessage')}")
        else:
            print(f"Response type: {type(body).__name__}")

        return 0 if status_code < 400 else 1
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
