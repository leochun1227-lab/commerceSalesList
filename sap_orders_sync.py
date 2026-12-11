#!/usr/bin/env python3
"""
SAP HANA -> Firebase: factory sales orders that are not goods-issued yet, with their approval status and
whether a sales-order BOM already exists. The "SO BOM" page of the Commerce dashboard reads this.

Runs on a PC inside the company network (SAP is not reachable from Render). It only runs SELECT statements.

  py sap_orders_sync.py             read SAP and write <firebase>/commerce/sap
  py sap_orders_sync.py --dry-run   read SAP and write sap_orders.json next to this file (nothing goes to Firebase)

Connection to SAP HANA (one of):
  SAP_HANA_DSN   full ODBC connection string, or
  SAP_HANA_KEY   name of an hdbuserstore key (default HANA_RO), i.e. DRIVER={HDBODBC};SERVERNODE=@HANA_RO

Firebase (one of):
  FIREBASE_SERVICE_ACCOUNT_JSON   the service account JSON (its content or a file path), same as the Render job.
                                  When it is not set, the key file next to this script is used: the file as downloaded
                                  from Firebase (*-firebase-adminsdk-*.json) or firebase-service-account.json.
                                  Never commit that file - both names are in .gitignore.
  FIREBASE_DB_SECRET              a database secret

Optional: SAP_SCHEMA (SAPHANADB), SAP_CLIENT (800), SALES_ORG (3110), CS_FIREBASE_URL, SAP_FIREBASE_PATH (commerce/sap)
Needs: pip install pyodbc google-auth requests
"""
import argparse
import datetime as dt
import json
import os
import re
import socket
import sys
import time
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

HERE = Path(__file__).resolve().parent
SCHEMA = os.environ.get("SAP_SCHEMA", "SAPHANADB")
CLIENT = os.environ.get("SAP_CLIENT", "800")
SALES_ORG = os.environ.get("SALES_ORG", "3110")
FIREBASE_URL = os.environ.get("CS_FIREBASE_URL", "https://saleslistforplanning-default-rtdb.asia-southeast1.firebasedatabase.app")
FIREBASE_PATH = os.environ.get("SAP_FIREBASE_PATH", "commerce/sap").strip("/")
for _name, _value in (("SAP_SCHEMA", SCHEMA), ("SAP_CLIENT", CLIENT), ("SALES_ORG", SALES_ORG)):
    if not re.fullmatch(r"[A-Za-z0-9_]+", _value):
        raise SystemExit(f"{_name} may only contain letters, digits and _")

# One row per vehicle item (material Z1..., not rejected) of a sales order of the factory sales organisation that has
# no delivery with a posted goods issue. Approval = user status of the order (the one transaction ZSD011 changes):
# E0001 SO Creation -> E0002 FI Approval -> E0003 PMC Approval; intercompany orders (ZT01) carry no status profile.
# SO BOM = an entry in KDST for the order item (what ZPPC03 creates).
QUERY = f"""
WITH V AS (
  SELECT K.VBELN, K.AUART, K.ERDAT, K.KUNNR, K.BSTNK, K.OBJNR, K.GBSTK, P.POSNR, P.MATNR, P.ARKTX
  FROM {SCHEMA}.VBAK K JOIN {SCHEMA}.VBAP P ON P.MANDT = K.MANDT AND P.VBELN = K.VBELN
  WHERE K.MANDT = '{CLIENT}' AND K.VKORG = '{SALES_ORG}' AND K.VBTYP = 'C'
    AND P.MATNR LIKE 'Z1%' AND P.PSTYV IN ('TAN', 'ZAR') AND P.ABGRU = ''
    AND NOT EXISTS (SELECT 1 FROM {SCHEMA}.LIPS L JOIN {SCHEMA}.LIKP H ON H.MANDT = L.MANDT AND H.VBELN = L.VBELN
                    WHERE L.MANDT = '{CLIENT}' AND L.VGBEL = K.VBELN AND L.VGPOS = P.POSNR AND H.WBSTK = 'C')
)
SELECT V.VBELN, V.AUART, V.ERDAT, V.BSTNK, V.GBSTK, V.MATNR, V.ARKTX, C.NAME1, SN.SERNR,
       O.STSMA, ST.ESTAT, AP.UDATE AS APPROVED_ON, AP.USNAM AS APPROVED_BY,
       B.STLNR, BK.ANDAT AS BOM_CREATED, BI.N_ITEMS AS BOM_ITEMS, D.DELIV
FROM V
LEFT JOIN {SCHEMA}.KNA1 C ON C.MANDT = '{CLIENT}' AND C.KUNNR = V.KUNNR
LEFT JOIN (SELECT R.SDAUFNR, R.POSNR, MAX(S.SERNR) AS SERNR FROM {SCHEMA}.SER02 R
           JOIN {SCHEMA}.OBJK S ON S.MANDT = R.MANDT AND S.OBKNR = R.OBKNR
           WHERE R.MANDT = '{CLIENT}' GROUP BY R.SDAUFNR, R.POSNR) SN ON SN.SDAUFNR = V.VBELN AND SN.POSNR = V.POSNR
LEFT JOIN {SCHEMA}.JSTO O ON O.MANDT = '{CLIENT}' AND O.OBJNR = V.OBJNR AND V.OBJNR <> ''
LEFT JOIN (SELECT OBJNR, MAX(STAT) AS ESTAT FROM {SCHEMA}.JEST
           WHERE MANDT = '{CLIENT}' AND INACT = '' AND STAT LIKE 'E%' AND OBJNR LIKE 'VB%' GROUP BY OBJNR) ST
       ON ST.OBJNR = V.OBJNR AND V.OBJNR <> ''
LEFT JOIN (SELECT OBJNR, UDATE, USNAM, ROW_NUMBER() OVER (PARTITION BY OBJNR ORDER BY UDATE DESC, UTIME DESC) AS RN
           FROM {SCHEMA}.JCDS WHERE MANDT = '{CLIENT}' AND STAT = 'E0003' AND INACT = '' AND OBJNR LIKE 'VB%') AP
       ON AP.OBJNR = V.OBJNR AND V.OBJNR <> '' AND AP.RN = 1
LEFT JOIN (SELECT VBELN, VBPOS, MAX(STLNR) AS STLNR, MAX(STLAL) AS STLAL FROM {SCHEMA}.KDST
           WHERE MANDT = '{CLIENT}' GROUP BY VBELN, VBPOS) B ON B.VBELN = V.VBELN AND B.VBPOS = V.POSNR
LEFT JOIN (SELECT STLNR, STLAL, MIN(ANDAT) AS ANDAT FROM {SCHEMA}.STKO
           WHERE MANDT = '{CLIENT}' AND STLTY = 'K' GROUP BY STLNR, STLAL) BK ON BK.STLNR = B.STLNR AND BK.STLAL = B.STLAL
LEFT JOIN (SELECT STLNR, COUNT(*) AS N_ITEMS FROM {SCHEMA}.STPO
           WHERE MANDT = '{CLIENT}' AND STLTY = 'K' GROUP BY STLNR) BI ON BI.STLNR = B.STLNR
LEFT JOIN (SELECT VGBEL, VGPOS, MAX(VBELN) AS DELIV FROM {SCHEMA}.LIPS
           WHERE MANDT = '{CLIENT}' GROUP BY VGBEL, VGPOS) D ON D.VGBEL = V.VBELN AND D.VGPOS = V.POSNR
ORDER BY V.ERDAT DESC, V.VBELN DESC
"""

# The page reads the rows by these names. New fields are only ever appended.
FIELDS = ["so", "chassis", "type", "model", "matnr", "customer", "ref", "created", "appr", "apprOn", "apprBy",
          "bom", "bomOn", "bomItems", "deliv", "status"]


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def text(value):
    return "" if value is None else str(value).replace("\xa0", " ").strip()


def day(value):
    value = text(value)
    return f"{value[:4]}-{value[4:6]}-{value[6:8]}" if len(value) == 8 and value != "00000000" else ""


def read_sap():
    import pyodbc
    dsn = os.environ.get("SAP_HANA_DSN") or "DRIVER={HDBODBC};SERVERNODE=@" + os.environ.get("SAP_HANA_KEY", "HANA_RO")
    if not QUERY.lstrip().upper().startswith(("SELECT", "WITH")):
        raise RuntimeError("read-only script: SELECT statements only")
    with pyodbc.connect(dsn, autocommit=True, timeout=30) as cn:
        cur = cn.cursor()
        cur.execute(QUERY)
        names = [d[0] for d in cur.description]
        records = [dict(zip(names, row)) for row in cur.fetchall()]
    rows = []
    for r in records:
        has_flow = bool(text(r["STSMA"]))
        approved = has_flow and text(r["ESTAT"]) == "E0003"
        rows.append([
            text(r["VBELN"]),
            (text(r["SERNR"]) or text(r["BSTNK"]).split("/")[0]).upper(),   # serial number, else the PO reference
            text(r["AUART"]),
            text(r["ARKTX"]),
            text(r["MATNR"]),
            text(r["NAME1"]),
            text(r["BSTNK"]),
            day(r["ERDAT"]),
            text(r["ESTAT"]) if has_flow else "",            # "" = this order type has no approval flow
            day(r["APPROVED_ON"]) if approved else "",
            text(r["APPROVED_BY"]) if approved else "",
            text(r["STLNR"]),
            day(r["BOM_CREATED"]),
            int(r["BOM_ITEMS"] or 0),
            text(r["DELIV"]),
            text(r["GBSTK"]),
        ])
    return rows


class Firebase:
    def __init__(self):
        self.sa = os.environ.get("FIREBASE_SERVICE_ACCOUNT_JSON") or ""
        if not self.sa:
            key_files = sorted(HERE.glob("firebase-service-account.json")) + sorted(HERE.glob("*-firebase-adminsdk-*.json"))
            if key_files:
                self.sa = str(key_files[0])
        self.secret = os.environ.get("FIREBASE_DB_SECRET") or ""
        self._creds = None

    def _auth(self):
        if not self.sa and not self.secret:
            raise RuntimeError("No Firebase key: set FIREBASE_SERVICE_ACCOUNT_JSON or put the service account JSON file "
                               "next to this script (see the top of the file). Use --dry-run to test without Firebase.")
        if self.sa:
            if self._creds is None:
                from google.oauth2 import service_account
                scopes = ["https://www.googleapis.com/auth/firebase.database", "https://www.googleapis.com/auth/userinfo.email"]
                if self.sa.lstrip().startswith("{"):
                    self._creds = service_account.Credentials.from_service_account_info(json.loads(self.sa), scopes=scopes)
                else:
                    path = self.sa if os.path.isabs(self.sa) else str(HERE / self.sa)
                    self._creds = service_account.Credentials.from_service_account_file(path, scopes=scopes)
            if not self._creds.valid:
                import google.auth.transport.requests
                self._creds.refresh(google.auth.transport.requests.Request())
            return "access_token=" + self._creds.token
        if self.secret:
            return "auth=" + self.secret
        return ""

    def put(self, path, body):
        auth = self._auth()
        url = f"{FIREBASE_URL.rstrip('/')}/{path}.json" + ("?" + auth if auth else "")
        data = json.dumps(body, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        for attempt in range(4):
            try:
                with urlopen(Request(url, data=data, method="PUT", headers={"Content-Type": "application/json"}), timeout=120) as r:
                    r.read()
                    return len(data)
            except HTTPError as e:
                msg = e.read().decode("utf-8", "replace")[:300]
                if e.code in (401, 403):
                    raise RuntimeError(f"Firebase refused the write ({e.code}): {msg}. Check FIREBASE_SERVICE_ACCOUNT_JSON.")
                if attempt == 3:
                    raise RuntimeError(f"Firebase write failed ({e.code}): {msg}")
            except (URLError, TimeoutError, OSError) as e:
                if attempt == 3:
                    raise RuntimeError(f"Firebase write failed: {e}")
            time.sleep(3 * (attempt + 1))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dry-run", action="store_true", help="write sap_orders.json next to this file instead of Firebase")
    args = ap.parse_args()

    t0 = time.time()
    rows = read_sap()
    if not rows:
        raise RuntimeError("SAP returned no orders - nothing written, so that the page keeps the last good list.")
    payload = {
        "meta": {"at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"), "rows": len(rows),
                 "salesOrg": SALES_ORG, "host": socket.gethostname(), "version": 1},
        "fields": FIELDS,
        "rows": rows,
    }
    waiting = sum(1 for r in rows if r[8] in ("E0001", "E0002"))
    no_bom = sum(1 for r in rows if not r[11])
    log(f"SAP: {len(rows)} factory orders not goods-issued, {waiting} waiting for approval, {no_bom} without SO BOM")
    if args.dry_run:
        out = HERE / "sap_orders.json"
        out.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        log("dry run: wrote", out.name, "- nothing sent to Firebase")
    else:
        size = Firebase().put(FIREBASE_PATH, payload)
        log(f"Firebase: /{FIREBASE_PATH} written ({size / 1e3:.0f} kB)")
    log(f"finished in {time.time() - t0:.0f} s")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:  # keep a readable message in the Task Scheduler log
        log("FAILED:", exc)
        sys.exit(1)
