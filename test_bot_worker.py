#!/usr/bin/env python3
"""Unit & integration tests for bot_worker.py (including real Playwright mock PPSR-B2G test)."""

from __future__ import annotations

import http.server
import socketserver
import threading
import urllib.parse
from email.message import EmailMessage
from pathlib import Path
from typing import List, Tuple
from unittest.mock import MagicMock

import pytest

import bot_worker as bw


# ------------------------------------------------------------------------------
# Helpers
# ------------------------------------------------------------------------------


def make_raw_email(
    subject: str,
    body: str,
    sender: str = "Dealer Dispatch <sales@huntervalleytoyota.com.au>",
    message_id: str = "<msg-001@example.com>",
    uid: str = "101",
) -> bw.RawEmail:
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = "test@valleyauctions.com.au"
    msg["Subject"] = subject
    msg["Message-ID"] = message_id
    msg.set_content(body)
    return bw.parse_raw_email_bytes(msg.as_bytes(), uid=uid)


def make_test_config(tmp_path: Path, dry_run: bool = True) -> bw.WorkerConfig:
    cfg = bw.WorkerConfig(
        dry_run=dry_run,
        log_dir=tmp_path / "logs",
        state_db_path=tmp_path / "data" / "state.db",
        ppsr_evidence_dir=tmp_path / "logs" / "ppsr_evidence",
        vendor_map={
            "valley motor group": "VALMOT01",
            "hunter valley toyota": "HVTOY01",
        },
        smtp_enabled=False,
        playwright_headless=True,
    )
    return cfg


# ------------------------------------------------------------------------------
# 1. Config & Email Domain Verification Tests
# ------------------------------------------------------------------------------


def test_config_warns_on_valleyauctins_typo(tmp_path: Path) -> None:
    env_file = tmp_path / "config.env"
    env_file.write_text(
        "IMAP_USER=test@valleyauctins.com.au\nIMAP_PASSWORD=secret\nDRY_RUN=true\n",
        encoding="utf-8",
    )
    cfg = bw.WorkerConfig.from_env_file(env_file)
    warnings = cfg.validate_and_warn()
    assert any("valleyauctins.com.au" in w and "valleyauctions.com.au" in w for w in warnings)


def test_config_accepts_correct_domain(tmp_path: Path) -> None:
    env_file = tmp_path / "config.env"
    env_file.write_text(
        "IMAP_USER=test@valleyauctions.com.au\nIMAP_PASSWORD=realpass123\nDRY_RUN=true\n",
        encoding="utf-8",
    )
    cfg = bw.WorkerConfig.from_env_file(env_file)
    warnings = cfg.validate_and_warn()
    assert not any("valleyauctins" in w for w in warnings)


def test_outlook_com_backend_selection(tmp_path: Path) -> None:
    env_file = tmp_path / "config.env"
    env_file.write_text(
        "EMAIL_BACKEND=outlook_com\nIMAP_USER=test@valleyauctions.com.au\nDRY_RUN=true\n",
        encoding="utf-8",
    )
    cfg = bw.WorkerConfig.from_env_file(env_file)
    assert cfg.email_backend == "outlook_com"
    assert not any("IMAP_PASSWORD" in w for w in cfg.validate_and_warn())
    cfg.state_db_path = tmp_path / "state.db"
    worker = bw.RpaWorker(cfg)
    assert isinstance(worker.monitor, bw.OutlookComEmailMonitor)
    assert isinstance(worker.alerter, bw.OutlookComAlerter)


def test_graph_backend_fetch_finalize_and_alert(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    env_file = tmp_path / "config.env"
    env_file.write_text(
        "EMAIL_BACKEND=graph\nGRAPH_CLIENT_ID=00000000-1111-2222-3333-444444444444\n"
        "IMAP_USER=test@valleyauctions.com.au\nALERT_EMAIL_TO=rcoles@valleyauctions.com.au\nDRY_RUN=false\n",
        encoding="utf-8",
    )
    cfg = bw.WorkerConfig.from_env_file(env_file)
    cfg.state_db_path = tmp_path / "state.db"
    assert cfg.email_backend == "graph"

    worker = bw.RpaWorker(cfg)
    assert isinstance(worker.monitor, bw.GraphEmailMonitor)
    assert isinstance(worker.alerter, bw.GraphAlerter)

    fake_auth = MagicMock()
    fake_auth.get_access_token.return_value = "fake-token"
    calls: List[Tuple[str, str, object]] = []

    def fake_graph_req(method: str, url: str, token: str, payload: object = None, extra_headers: object = None, timeout: int = 30) -> dict:
        calls.append((method, url, payload))
        if method == "GET" and "/messages?" in url:
            return {
                "value": [
                    {
                        "id": "AAMk-123",
                        "internetMessageId": "<graph-001@valleyauctions.com.au>",
                        "subject": "Vehicle Purchase Intake",
                        "from": {"emailAddress": {"name": "Hunter Valley Toyota", "address": "sales@hvtoyota.com.au"}},
                        "receivedDateTime": "2026-12-03T01:00:00Z",
                        "body": {"contentType": "text", "content": "VIN: MR0HA3CD400123456\nPrice: $45,000"},
                    }
                ]
            }
        return {}

    monkeypatch.setattr(bw, "_graph_api_request", fake_graph_req)

    monitor = bw.GraphEmailMonitor(cfg, auth=fake_auth)
    unread = monitor.fetch_unread()
    assert len(unread) == 1
    assert unread[0].uid == "AAMk-123"
    assert unread[0].message_id == "<graph-001@valleyauctions.com.au>"
    assert "MR0HA3CD400123456" in unread[0].body_text
    assert "/users/test%40valleyauctions.com.au/mailFolders/Inbox/messages?" in calls[0][1]

    monitor.finalize_message("AAMk-123")
    assert any(m == "PATCH" and p == {"isRead": True} for m, _u, p in calls)

    alerter = bw.GraphAlerter(cfg, auth=fake_auth)
    alerter.send_alert("WITHHOLD ALERT", "PPSR failed.")
    assert any(m == "POST" and "/sendMail" in u for m, u, _p in calls)


# ------------------------------------------------------------------------------
# 2. Email Classification & Field Extraction Tests
# ------------------------------------------------------------------------------


def test_ignores_non_vehicle_emails(tmp_path: Path) -> None:
    parser = bw.VehicleEmailParser(make_test_config(tmp_path))

    newsletter = make_raw_email(
        subject="Weekly Office Catering Menu",
        body="Hi team, please submit your lunch orders before 2pm Friday.",
    )
    assert parser.is_vehicle_email(newsletter) is False

    own_alert = make_raw_email(
        subject="[CarsPlus RPA] WITHHOLD ALERT - PPSR Not Cleared (VIN JTMHU09J604123456)",
        body="VIN: JTMHU09J604123456",
    )
    assert parser.is_vehicle_email(own_alert) is False


def test_extracts_full_vehicle_intake_fields(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path)
    parser = bw.VehicleEmailParser(cfg)
    raw = make_raw_email(
        subject="Vehicle Purchase Intake - 2022 Toyota Hilux",
        body=(
            "Hi Valley Auctions,\n\n"
            "Please book the following dealer purchase for pickup:\n"
            "Vendor Name: Hunter Valley Toyota\n"
            "VIN: MR0HA3CD400123456\n"
            "Rego: NSW99A\n"
            "Year: 2022\n"
            "Make: Toyota\n"
            "Model: Hilux SR5\n"
            "Style: Dual Cab\n"
            "Colour: Glacier White\n"
            "Purchase Price: $48,500.00 inc GST\n"
        ),
    )
    assert parser.is_vehicle_email(raw) is True
    intake = parser.extract(raw)
    assert intake.vendor_name == "Hunter Valley Toyota"
    # Auto-matched from vendor_map!
    assert intake.account_key == "HVTOY01"
    assert intake.vin == "MR0HA3CD400123456"
    assert intake.rego == "NSW99A"
    assert intake.year == "2022"
    assert intake.make == "Toyota"
    assert intake.model == "Hilux SR5"
    assert intake.style == "Dual Cab"
    assert intake.colour == "Glacier White"
    assert intake.price == "48500.00"
    assert intake.missing_mandatory_fields() == []


def test_rejects_invalid_vin_with_illegal_iso3779_chars(tmp_path: Path) -> None:
    assert bw.is_valid_vin("MROHA3CD400123456") is False  # letter O is invalid per ISO 3779
    assert bw.is_valid_vin("MR0HA3CD400123456") is True


def test_extracts_titan_dms_pdf_invoice_forwarded_by_titles(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path)
    parser = bw.VehicleEmailParser(cfg)
    raw = make_raw_email(
        sender="Titles <titles@valleyauctions.com.au>",
        subject="Fw: Used Vehicle Invoice - 968240",
        body=(
            "From: Matthew Greatbatch <Matt.Greatbatch@tonyleahey.com.au>\n"
            "To: Titles <titles@valleyauctions.com.au>\n"
            "Subject: FW: Used Vehicle Invoice - 968240\n"
            "GM Ford & Used Cars\n"
            "Tony Leahey Motor Group\n"
            "25 Cameron Place Orange NSW 2800\n"
            "--- PDF ATTACHMENT: Used Vehicle Invoice - 968240.PDF ---\n"
            "Vehicle Sub-Total excluding G.S.T.\n"
            "$909.09\n"
            "$9,090.91\n"
            "$10,000.00\n"
            "USED VEHICLE       TOYOTA Kluger GSU50R GXL Wagon 7st 5dr Spts Auto 8sp 2WD 3.5i   $9,090.91\n"
            "Vehicle Colour: Silver\n"
            "GOODS WILL BE DELIVERED ON RECEIPT OF BALANCE OWING $10,000.00\n"
            "Account:Axprey Pty Ltd NAB BSB:\n"
            "TAX INVOICE\n"
            "Invoice To : Valley Motor Auctions Pty Ltd\n"
            "Build Date:EngineRego Expiry: Odometer:\n"
            "VIN No:Stock No:Rego No:\n"
            "5TDZZ3FH00S217749EXS29M 01/08/2017\n"
            "01/06/20172GRF333640\n"
            "26/07/2027\n"
            "01/12/2026\n"
        ),
    )
    assert parser.is_vehicle_email(raw) is True
    intake = parser.extract(raw)
    assert intake.vendor_name == "Tony Leahey Motor Group"
    assert intake.vin == "5TDZZ3FH00S217749"
    assert intake.rego == "EXS29M"
    assert intake.year == "2017"
    assert intake.make == "Toyota"
    assert intake.model == "Kluger GXL"
    assert intake.style == "Wagon"
    assert intake.colour == "Silver"
    assert intake.price == "10000.00"
    assert intake.missing_mandatory_fields(allow_dealer_name_search=True) == []


def test_flags_missing_vin_for_manual_review(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path)
    alerter = MagicMock()
    carsplus = MagicMock()
    ppsr = MagicMock()
    monitor = MagicMock()

    worker = bw.RpaWorker(
        config=cfg,
        monitor=monitor,
        alerter=alerter,
        carsplus=carsplus,
        ppsr_portal=ppsr,
    )

    raw = make_raw_email(
        subject="Tax Invoice - Vehicle Purchase",
        body=(
            "--- PDF ATTACHMENT: Tax_Invoice_Missing_VIN.pdf ---\n"
            "TAX INVOICE\n"
            "Dealer: Valley Motor Group\n"
            "Rego: XYZ123\n"
            "Year: 2021\n"
            "Make: Ford\n"
            "Model: Ranger\n"
            "Balance Payable: $39,000.00\n"
        ),
        message_id="<missing-vin@example.com>",
    )
    outcome = worker.process_email(raw)
    assert outcome.state == "MANUAL_REVIEW_MISSING_FIELDS"
    assert alerter.send_alert.called
    carsplus.book_pickup.assert_not_called()
    carsplus.book_pickup_batch.assert_not_called()
    ppsr.submit_and_verify_batch.assert_not_called()


def test_flags_missing_account_key_when_dealer_search_disabled(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path)
    cfg.allow_dealer_name_search = False
    alerter = MagicMock()
    carsplus = MagicMock()
    monitor = MagicMock()

    worker = bw.RpaWorker(config=cfg, monitor=monitor, alerter=alerter, carsplus=carsplus)
    raw = make_raw_email(
        subject="Vehicle Intake",
        body=(
            "Vendor: Unlisted Motors Pty Ltd\n"
            "VIN: 6FPAAAJGSW8R12345\n"
            "Rego: AAA111\n"
            "Year: 2020\n"
            "Make: Mazda\n"
            "Model: CX-5\n"
            "Price: $27,500\n"
        ),
        message_id="<missing-acct@example.com>",
    )
    outcome = worker.process_email(raw)
    assert outcome.state == "MANUAL_REVIEW_MISSING_FIELDS"
    assert alerter.send_alert.called
    carsplus.book_pickup.assert_not_called()


# ------------------------------------------------------------------------------
# 3. End-to-End Orchestrator Workflow Tests (Cleared vs Withheld vs Compliance)
# ------------------------------------------------------------------------------


def _sample_valid_email(msg_id: str = "<valid-001@example.com>") -> bw.RawEmail:
    return make_raw_email(
        subject="Vehicle Purchase - 2023 Mazda CX-5",
        body=(
            "Dealer Name: Valley Motor Group\n"
            "Account Key: VALMOT01\n"
            "VIN: JM0KF4WLA00987654\n"
            "Rego: VMA202\n"
            "Year: 2023\n"
            "Make: Mazda\n"
            "Model: CX-5 Touring\n"
            "Style: SUV\n"
            "Colour: Soul Red\n"
            "Purchase Price: $34,900\n"
        ),
        message_id=msg_id,
    )


def test_dry_run_end_to_end(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=True)
    worker = bw.RpaWorker(config=cfg)

    # 1) Plain email body (no invoice attachment) -> Tax Invoice = NO -> WITHHELD_COMPLIANCE_REVIEW
    body_outcome = worker.process_email(_sample_valid_email("<dryrun-body-001@example.com>"))
    assert body_outcome.state == "WITHHELD_COMPLIANCE_REVIEW"
    assert body_outcome.payment is not None and body_outcome.payment.tax_invoice_received == "NO"
    assert body_outcome.payment.payment_status == "WITHHOLD"

    # 2) Email with attached PDF Tax Invoice -> Tax Invoice = YES -> APPROVED_OK_TO_PAY
    inv_email = _sample_valid_email("<dryrun-inv-001@example.com>")
    inv_email.body_text = "--- PDF ATTACHMENT: Tax Invoice 1234.pdf ---\nTAX INVOICE\n" + inv_email.body_text
    outcome = worker.process_email(inv_email)
    assert outcome.state == "APPROVED_OK_TO_PAY"
    assert outcome.booking is not None and outcome.booking.mta_no.startswith("DRY-MTA-")
    assert outcome.ppsr is not None and outcome.ppsr.is_cleared is True
    assert outcome.payment is not None and outcome.payment.payment_status == "OK TO PAY"


def test_live_workflow_happy_path_approves_payment(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=False)
    monitor = MagicMock()
    alerter = MagicMock()
    carsplus = MagicMock()
    ppsr_portal = MagicMock()

    carsplus.book_pickup.return_value = bw.BookingResult(mta_no="MTA778899", account_key="VALMOT01")
    carsplus.create_ppsr_batch.return_value = "4412"
    ppsr_portal.submit_and_verify_batch.return_value = bw.PpsrResult(
        batch_no="4412",
        vin="JM0KF4WLA00987654",
        ppsr_status="CLEARED",
        wovr_status="CLEAR",
        result_url="http://192.168.199.12/PPSR/PPSRBatchResult.aspx?BatchNum=4412",
    )
    carsplus.alter_payment_status_to_ok.return_value = bw.PaymentCheckStatus(
        tax_invoice_received="YES",
        stat_dec_received="YES",
        dispute="NO",
        ppsr_status="CLEARED",
        payment_status="OK TO PAY",
    )

    worker = bw.RpaWorker(
        config=cfg,
        monitor=monitor,
        alerter=alerter,
        carsplus=carsplus,
        ppsr_portal=ppsr_portal,
    )
    outcome = worker.process_email(_sample_valid_email("<live-ok-001@example.com>"))

    assert outcome.state == "APPROVED_OK_TO_PAY"
    carsplus.book_pickup.assert_called_once()
    carsplus.create_ppsr_batch.assert_called_once()
    ppsr_portal.submit_and_verify_batch.assert_called_once_with("4412", "JM0KF4WLA00987654")
    carsplus.sync_ppsr_reply.assert_called_once()
    carsplus.alter_payment_status_to_ok.assert_called_once()
    alerter.send_alert.assert_not_called()
    monitor.finalize_message.assert_called_once()

    # Duplicate email protection
    dup_outcome = worker.process_email(_sample_valid_email("<live-ok-001@example.com>"))
    assert dup_outcome.state == "SKIPPED_DUPLICATE"


def test_live_workflow_ppsr_encumbered_withholds_payment_and_alerts(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=False)
    monitor = MagicMock()
    alerter = MagicMock()
    carsplus = MagicMock()
    ppsr_portal = MagicMock()

    carsplus.book_pickup.return_value = bw.BookingResult(mta_no="MTA778900", account_key="VALMOT01")
    carsplus.create_ppsr_batch.return_value = "4413"
    ppsr_portal.submit_and_verify_batch.return_value = bw.PpsrResult(
        batch_no="4413",
        vin="JM0KF4WLA00987654",
        ppsr_status="ENCUMBERED",
        wovr_status="CLEAR",
        result_url="http://192.168.199.12/PPSR/PPSRBatchResult.aspx?BatchNum=4413",
    )

    carsplus.alter_payment_status_to_ok.return_value = bw.PaymentCheckStatus(
        tax_invoice_received="YES",
        stat_dec_received="YES",
        dispute="NO",
        ppsr_status="ENCUMBERED",
        payment_status="WITHHOLD",
    )

    worker = bw.RpaWorker(
        config=cfg,
        monitor=monitor,
        alerter=alerter,
        carsplus=carsplus,
        ppsr_portal=ppsr_portal,
    )
    outcome = worker.process_email(_sample_valid_email("<live-enc-001@example.com>"))

    assert outcome.state == "WITHHELD_PPSR_ALERT"
    carsplus.sync_ppsr_reply.assert_called_once()
    carsplus.alter_payment_status_to_ok.assert_called_once()
    assert carsplus.alter_payment_status_to_ok.call_args.kwargs.get("allow_withhold_save") is True
    assert outcome.payment is not None and outcome.payment.payment_status == "WITHHOLD"
    alerter.send_alert.assert_called_once()
    alert_subj = alerter.send_alert.call_args.kwargs["subject"]
    assert "WITHHOLD" in alert_subj


def test_live_workflow_compliance_mismatch_keeps_withhold(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=False)
    monitor = MagicMock()
    alerter = MagicMock()
    carsplus = MagicMock()
    ppsr_portal = MagicMock()

    carsplus.book_pickup.return_value = bw.BookingResult(mta_no="MTA778901", account_key="VALMOT01")
    carsplus.create_ppsr_batch.return_value = "4414"
    ppsr_portal.submit_and_verify_batch.return_value = bw.PpsrResult(
        batch_no="4414",
        vin="JM0KF4WLA00987654",
        ppsr_status="CLEARED",
        wovr_status="CLEAR",
        result_url="http://192.168.199.12/PPSR/PPSRBatchResult.aspx?BatchNum=4414",
    )
    carsplus.alter_payment_status_to_ok.return_value = bw.PaymentCheckStatus(
        tax_invoice_received="YES",
        stat_dec_received="NO",
        dispute="NO",
        ppsr_status="CLEARED",
        payment_status="WITHHOLD",
    )

    worker = bw.RpaWorker(
        config=cfg,
        monitor=monitor,
        alerter=alerter,
        carsplus=carsplus,
        ppsr_portal=ppsr_portal,
    )
    outcome = worker.process_email(_sample_valid_email("<live-comp-001@example.com>"))

    assert outcome.state == "WITHHELD_COMPLIANCE_REVIEW"
    alerter.send_alert.assert_called_once()


# ------------------------------------------------------------------------------
# 4. Real Playwright Integration Test Against Local Mock PPSR-B2G Portal
# ------------------------------------------------------------------------------


def _start_mock_ppsr_server(
    vin_results: dict[str, Tuple[str, str]],
) -> Tuple[socketserver.TCPServer, str, List[str]]:
    submitted_payloads: List[str] = []

    class MockPpsrHandler(http.server.BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: object) -> None:  # noqa: A003
            return

        def do_GET(self) -> None:  # noqa: N802
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)
            batch_num = qs.get("BatchNum", ["1001"])[0]

            if parsed.path.endswith("/PPSR-Batch.aspx"):
                rows_html = []
                for idx, vin in enumerate(vin_results.keys()):
                    rows_html.append(
                        f"<tr>"
                        f"<td><input type='checkbox' name='send_{idx}' value='{vin}' /></td>"
                        f"<td>MTA{5000 + idx}</td>"
                        f"<td>{vin}</td>"
                        f"<td>NOT CHECKED</td>"
                        f"</tr>"
                    )
                html_doc = f"""
                <html><body>
                  <h1>CarsPlus PPSR-B2G Batch {batch_num}</h1>
                  <form method="POST" action="/PPSR/PPSR-Batch.aspx?BatchNum={batch_num}">
                    <table id="gvBatch">
                      <tr><th>Send</th><th>MTA No</th><th>VIN</th><th>Status</th></tr>
                      {''.join(rows_html)}
                    </table>
                    <input type="submit" id="btnSendBatch" value="Send Batch" />
                  </form>
                </body></html>
                """
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                self.wfile.write(html_doc.encode("utf-8"))
                return

            if parsed.path.endswith("/PPSRBatchResult.aspx"):
                rows_html = []
                for idx, (vin, (ppsr_st, wovr_st)) in enumerate(vin_results.items()):
                    rows_html.append(
                        f"<tr>"
                        f"<td>MTA{5000 + idx}</td>"
                        f"<td>{vin}</td>"
                        f"<td>{ppsr_st}</td>"
                        f"<td>{wovr_st}</td>"
                        f"</tr>"
                    )
                html_doc = f"""
                <html><body>
                  <h1>CarsPlus PPSR-B2G Batch Results {batch_num}</h1>
                  <table id="gvResults">
                    <tr><th>MTA No</th><th>VIN</th><th>PPSR Status</th><th>WOVR Status</th></tr>
                    {''.join(rows_html)}
                  </table>
                </body></html>
                """
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                self.wfile.write(html_doc.encode("utf-8"))
                return

            self.send_response(404)
            self.end_headers()

        def do_POST(self) -> None:  # noqa: N802
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)
            batch_num = qs.get("BatchNum", ["1001"])[0]
            length = int(self.headers.get("Content-Length", "0"))
            body = self.rfile.read(length).decode("utf-8", errors="replace")
            submitted_payloads.append(body)

            self.send_response(302)
            self.send_header("Location", f"/PPSR/PPSRBatchResult.aspx?BatchNum={batch_num}")
            self.end_headers()

    httpd = socketserver.TCPServer(("127.0.0.1", 0), MockPpsrHandler)
    port = httpd.server_address[1]
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    return httpd, f"http://127.0.0.1:{port}/PPSR", submitted_payloads


def test_playwright_ppsr_portal_cleared_and_encumbered(tmp_path: Path) -> None:
    vin_clear = "MR0HA3CD400123456"
    vin_enc = "6FPAAAJGSW8R99999"
    httpd, base_url, submitted = _start_mock_ppsr_server(
        {
            vin_clear: ("CLEARED", "CLEAR"),
            vin_enc: ("ENCUMBERED", "WRITTEN OFF"),
        }
    )
    try:
        cfg = make_test_config(tmp_path, dry_run=False)
        cfg.ppsr_base_url = base_url
        cfg.playwright_headless = True
        driver = bw.PpsrPortalDriver(cfg)

        # Case 1: Cleared VIN
        res_clear = driver.submit_and_verify_batch("1042", vin_clear)
        assert res_clear.batch_no == "1042"
        assert res_clear.ppsr_status == "CLEARED"
        assert res_clear.wovr_status == "CLEAR"
        assert res_clear.is_cleared is True
        assert res_clear.evidence_path and Path(res_clear.evidence_path).exists()
        assert any(vin_clear in payload for payload in submitted)

        # Case 2: Encumbered / Written-off VIN
        res_enc = driver.submit_and_verify_batch("1043", vin_enc)
        assert res_enc.ppsr_status == "ENCUMBERED"
        assert res_enc.wovr_status == "WRITTEN OFF"
        assert res_enc.is_cleared is False
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_split_model_for_carsplus() -> None:
    assert bw._split_model_for_carsplus("Kluger GXL") == ("KLUGER", "GXL")
    assert bw._split_model_for_carsplus("HiLux SR5 4x4") == ("HILUX", "SR5 4X4")
    assert bw._split_model_for_carsplus("Land Cruiser Sahara") == ("LAND CRUISER", "SAHARA")
    assert bw._split_model_for_carsplus("Corolla Ascent Sport") == ("COROLLA", "ASCENT SPORT")
    assert bw._split_model_for_carsplus("RAV4") == ("RAV4", "")
    assert bw._split_model_for_carsplus("Santa Fe Highlander") == ("SANTA FE", "HIGHLANDER")


def test_extract_batch_num_from_url_and_guard(tmp_path: Path) -> None:
    extract = bw.CarsPlusDriver._extract_batch_num_from_url
    assert extract("http://192.168.199.12/PPSR/PPSR-Batch.aspx?BatchNum=48089") == "48089"
    assert extract("192.168.199.12/PPSR/PPSR-Batch.aspx?BatchNum=48089") == "48089"
    assert extract("http://192.168.199.12/PPSR/PPSR-Batch.aspx?foo=1&batchnum=12345") == "12345"
    assert extract("http://192.168.199.12/PPSR/PPSR-Batch.aspx") == ""

    cfg = make_test_config(tmp_path, dry_run=False)
    driver = bw.PpsrPortalDriver(cfg)
    with pytest.raises(bw.PpsrPortalError, match="BatchNum"):
        driver.submit_and_verify_batch("", "5TDZZ3FH00S217749")


def test_playwright_retrieve_certificates_loop_and_stock_no(tmp_path: Path) -> None:
    """Verify Playwright clicks Retrieve Certificates repeatedly until View Certificate link appears and captures Stock No."""
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
    from typing import Any
    from urllib.parse import parse_qs, urlparse

    pytest.importorskip("playwright.sync_api")

    vin = "5TDZZ3FH00S217749"
    retrieve_clicks = {"count": 0}

    class CertRetryHandler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            return

        def do_GET(self) -> None:
            parsed = urlparse(self.path)
            batch_num = parse_qs(parsed.query).get("BatchNum", ["48089"])[0]
            if parsed.path.endswith("/PPSR-Batch.aspx"):
                html = f"""<!doctype html><html><head><title>PPSR Batch</title></head><body>
                <form method="POST" action="/PPSR/PPSR-Batch.aspx?BatchNum={batch_num}">
                  <input type="submit" value="Send Batch" />
                  <table>
                    <tr><th>Stock No.</th><th>Rego</th><th>VIN</th><th>Status</th><th>Send</th></tr>
                    <tr><td>281795</td><td>EXS29M</td><td>{vin}</td><td>NOT CHECKED</td>
                    <td><input type="checkbox" name="send" checked /></td></tr>
                  </table>
                </form></body></html>"""
                body = html.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif parsed.path.endswith("/PPSRBatchResult.aspx"):
                cert_cell = '<a href="/PPSR/cert.pdf">View Certificate</a>' if retrieve_clicks["count"] >= 2 else ""
                html = f"""<!doctype html><html><head><title>PPSR Batch Result</title></head><body>
                <form method="POST" action="/PPSR/PPSRBatchResult.aspx?BatchNum={batch_num}">
                  <input type="submit" value="Retrieve Certificates" />
                </form>
                <table>
                  <tr><th>Stock No.</th><th>Rego</th><th>VIN</th><th>PPSR Status</th><th>WOVR Status</th><th>Filename</th></tr>
                  <tr><td>281795</td><td>EXS29M</td><td>{vin}</td><td>CLEARED</td><td>CLEAR</td><td>{cert_cell}</td></tr>
                </table></body></html>"""
                body = html.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            else:
                self.send_response(404)
                self.end_headers()

        def do_POST(self) -> None:
            length = int(self.headers.get("Content-Length", "0"))
            _ = self.rfile.read(length)
            parsed = urlparse(self.path)
            batch_num = parse_qs(parsed.query).get("BatchNum", ["48089"])[0]
            if parsed.path.endswith("/PPSRBatchResult.aspx"):
                retrieve_clicks["count"] += 1
            self.send_response(302)
            self.send_header("Location", f"/PPSR/PPSRBatchResult.aspx?BatchNum={batch_num}")
            self.end_headers()

    httpd = ThreadingHTTPServer(("127.0.0.1", 0), CertRetryHandler)
    port = httpd.server_address[1]
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    try:
        cfg = make_test_config(tmp_path, dry_run=False)
        cfg.ppsr_base_url = f"http://127.0.0.1:{port}/PPSR"
        cfg.playwright_headless = True
        driver = bw.PpsrPortalDriver(cfg)

        res = driver.submit_and_verify_batch("48089", vin)
        assert retrieve_clicks["count"] == 2
        assert res.certificate_ready is True
        assert res.stock_no == "281795"
        assert res.ppsr_status == "CLEARED"
        assert res.wovr_status == "CLEAR"
        assert res.is_cleared is True
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_has_tax_invoice_detection(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=True)
    parser = bw.VehicleEmailParser(cfg)

    # Plain email body without attachment -> has_tax_invoice must be False
    body_only = _sample_valid_email("<body-only@example.com>")
    parsed_body = parser.extract(body_only)
    assert parsed_body.has_tax_invoice is False

    # Email with attached PDF Tax Invoice -> has_tax_invoice must be True
    with_invoice = bw.RawEmail(
        uid="500",
        message_id="<pdf-inv@example.com>",
        sender="Titles <titles@valleyauctions.com.au>",
        subject="Fw: Used Vehicle Invoice - 968240",
        date="Thu, 03 Dec 2026 15:00:00 +1100",
        body_text=(
            "--- PDF ATTACHMENT: Used Vehicle Invoice - 968240.PDF ---\n"
            "TAX INVOICE\n"
            "Tony Leahey Motor Group\n"
            "5TDZZ3FH00S217749EXS29M 01/08/2017\n"
            "TOYOTA Kluger GXL Wagon Silver\n"
            "Balance Owing: $10,000.00\n"
        ),
    )
    parsed_inv = parser.extract(with_invoice)
    assert parsed_inv.has_tax_invoice is True


def test_parse_mta_from_dialog_text() -> None:
    real_dialog = (
        "carsplus(v3.43.1) - MTA Numbers\n"
        "OK\n"
        " 281802   EXS29M          2017   TOYOTA   KLUGER   WAGON"
    )
    assert bw.CarsPlusDriver._parse_mta_from_dialog_text(real_dialog) == "281802"
    assert bw.CarsPlusDriver._parse_mta_from_dialog_text("MTA No: 281805 created") == "281805"
    assert bw.CarsPlusDriver._parse_mta_from_dialog_text("carsplus(v3.43.1) - MTA Numbers") == ""


def test_new_england_toyota_wholesale_invoice_extraction(tmp_path: Path) -> None:
    import json

    cfg = make_test_config(tmp_path, dry_run=True)
    # Load the real vendor_map.example.json entries
    raw_map = json.loads(Path("vendor_map.example.json").read_text(encoding="utf-8"))
    cfg.apply_vendor_map(raw_map)
    parser = bw.VehicleEmailParser(cfg)
    raw = bw.RawEmail(
        uid="601",
        message_id="<net-inv-001@example.com>",
        sender="Titles <titles@valleyauctions.com.au>",
        subject="Fw: Wholesale Tax Invoice WI32000271",
        date="Thu, 03 Dec 2026 16:00:00 +1100",
        body_text=(
            "--- PDF ATTACHMENT: WI32000271.pdf ---\n"
            "New England Toyota                  WHOLESALE TAX INVOICE\n"
            "Drive the Feeling          TOYOTA\n"
            "SERVCO AUSTRALIA TAMWORTH PTY LTD\n"
            "91 Markham Street, Armidale NSW 2350          Customer Copy\n"
            "T: (02) 6774 9777 E: salesarm@newenglandtoyota.com.au\n"
            "ABN: 28 628 011 905 MD:071585 MVRL:55580\n"
            "National Australia Bank\n"
            "BSB: 084-004  Acc No: 70-929-0754\n"
            "INVOICE TO\n"
            "VALLEY MOTOR AUCTIONS\n"
            "Dealer Licence No. MD12913   Customer No. 11655\n"
            "DESCRIPTION OF VEHICLE                         REGISTRATION No.   OUR REFERENCE   SALE PRICE\n"
            "RANGE ROVER       2013 RANGE ROVER EVOQUE      PKB698             U39418          $6,100.00\n"
            "SD4 PURE 6 SP AUTOMATIC 5D WAGON DT4 DIESEL\n"
            "VIN: SALVA2AE5DH778772\n"
            "ENGINE: DZ784140865224DT\n"
            "BUILD DATE: 01/04/13\n"
            "ODO: 140000\n"
            "PPSR: 916765512\n"
            "Balance Payable (Includes GST)   $6,100.00\n"
            "GST Amount                       $554.55\n"
        ),
    )
    v = parser.extract(raw)
    assert v.account_key == "071585"
    assert v.vin == "SALVA2AE5DH778772"
    assert v.rego == "PKB698"
    assert v.year == "2013"
    assert v.make.upper() == "RANGE ROVER"
    assert v.model.upper() == "EVOQUE"
    assert v.style.upper() == "WAGON"
    assert v.price == "6100.00"
    assert v.has_tax_invoice is True


def test_christopher_thornton_private_vendor_invoice_extraction(tmp_path: Path) -> None:
    import json

    cfg = make_test_config(tmp_path, dry_run=True)
    raw_map = json.loads(Path("vendor_map.example.json").read_text(encoding="utf-8"))
    cfg.apply_vendor_map(raw_map)
    parser = bw.VehicleEmailParser(cfg)
    raw = bw.RawEmail(
        uid="602",
        message_id="<ct-vma-281474@example.com>",
        sender="Titles <titles@valleyauctions.com.au>",
        subject="Fw: TAX INVOICE CT-VMA-281474-FINAL",
        date="Sat, 21 Nov 2026 10:00:00 +1100",
        body_text=(
            "--- PDF ATTACHMENT: CT-VMA-281474-FINAL.pdf ---\n"
            "TAX INVOICE\n"
            "Date: 21 November 2026\n"
            "Invoice No: CT-VMA-281474-FINAL\n"
            "MTA Number: 281474\n"
            "SELLER / PAYEE                         BILL TO\n"
            "CHRISTOPHER JAMES THORNTON             Valley Motor Auctions Pty Ltd\n"
            "143 GONOO GONOO ROAD                   47 Munibung Road\n"
            "WEST TAMWORTH NSW 2340                 Cardiff NSW 2285\n"
            "ABN: 81 531 730 974\n"
            "Dealer Licence: MD103430\n"
            "VEHICLE SPECIFICATIONS\n"
            "Make / Model        KIA RIO                  Registration       CN30BP (NSW)\n"
            "Variant / Series    S JB MY10 (2010)         Engine Number      G4EDAH625651\n"
            "VIN / Chassis       KNADH513LB6723593        Odometer / Colour  269,906 Kms / SILVER\n"
            "Description                                                     Total (Inc. GST)\n"
            "Sale of Motor Vehicle\n"
            "2010 KIA RIO S • Reg: CN30BP • VIN: KNADH513LB6723593                    $500.00\n"
            "Subtotal (Excl. GST)                                                     $454.55\n"
            "GST (10%)                                                                 $45.45\n"
            "Total Amount Due                                                         $500.00\n"
            "PAYMENT & SETTLEMENT DETAILS\n"
            "Remit Payment To:\n"
            "Bank: NAB\n"
            "BSB: 082748\n"
            "Account Number: 262311108\n"
            "Account Name: CHRISTOPHER JAMES THORNTON\n"
        ),
    )
    v = parser.extract(raw)
    assert v.account_key == "THORNTON35405"
    assert v.account_type == "PRIVATE"
    assert v.vin == "KNADH513LB6723593"
    assert v.rego == "CN30BP"
    assert v.year == "2010"
    assert v.make.upper() == "KIA"
    assert v.model.upper() == "RIO"
    assert v.colour.upper() == "SILVER"
    assert v.price == "500.00"
    assert v.has_tax_invoice is True


def test_carsplus_workflow_modular_steps_dry_run(tmp_path: Path) -> None:
    import carsplus_workflow as cw

    cfg = make_test_config(tmp_path, dry_run=True)
    carsplus = bw.CarsPlusDriver(cfg)
    portal = bw.PpsrPortalDriver(cfg)
    vehicle = bw.VehicleIntake(
        vendor_name="New England Toyota",
        account_key="071585",
        vin="SALVA2AE5DH778772",
        rego="PKB698",
        year="2013",
        make="RANGE ROVER",
        model="EVOQUE",
        style="WAGON",
        colour="WHITE",
        price="6100.00",
        has_tax_invoice=True,
    )

    result = cw.run_full_vehicle_workflow(carsplus, portal, vehicle)
    assert result["approved_ok_to_pay"] is True
    assert result["payment"]["tax_invoice_received"] == "YES"
    assert result["payment"]["stat_dec_received"] == "YES"
    assert result["payment"]["dispute"] == "NO"
    assert result["payment"]["payment_status"] == "OK TO PAY"

    # Encumbered path saves statutory flags while keeping Payment Status = WITHHOLD
    encumbered_payment = cw.update_vehicle_payment_status(
        carsplus, vehicle, "281824", ppsr_cleared=False
    )
    assert encumbered_payment.tax_invoice_received == "YES"
    assert encumbered_payment.stat_dec_received == "YES"
    assert encumbered_payment.dispute == "NO"
    assert encumbered_payment.payment_status == "WITHHOLD"


def test_parse_vehicle_exists_popup() -> None:
    exists_msg = (
        "carsplus(v3.43.1) - Vehicle Exists: "
        "Vehicle: CN30BP\nAlready exists on the system.\n\nMTA No: 281826\n\nStatus: COLLECT"
    )
    parsed = bw.CarsPlusDriver._parse_vehicle_exists_popup(exists_msg)
    assert parsed == ("281826", "COLLECT")

    # Historical previously-sold vehicle notice must NOT be treated as active Vehicle Exists
    prior_msg = "carsplus(v3.43.1): This vehicle has been processed before with MTA No. 281794- Previous registration EXS29M"
    assert bw.CarsPlusDriver._parse_vehicle_exists_popup(prior_msg) is None


def test_live_workflow_stops_on_duplicate_vehicle_exists_warning(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=False)
    raw = _sample_valid_email("<dup-vehicle-exists@example.com>")
    monitor = MagicMock()
    alerter = MagicMock()
    carsplus = MagicMock()
    portal = MagicMock()

    carsplus.book_pickup.side_effect = bw.DuplicateVehicleError(
        "Vehicle CN30BP already exists in CarsPlus (MTA No: 281826, Status: COLLECT).",
        existing_mta="281826",
        existing_status="COLLECT",
    )

    worker = bw.RpaWorker(
        config=cfg,
        monitor=monitor,
        alerter=alerter,
        carsplus=carsplus,
        ppsr_portal=portal,
    )
    outcome = worker.process_email(raw)
    assert outcome.state == "SKIPPED_ALREADY_IN_CARSPLUS"
    assert outcome.booking is not None and outcome.booking.mta_no == "281826"
    carsplus.create_ppsr_batch.assert_not_called()
    portal.submit_and_verify_batch.assert_not_called()
    carsplus.sync_ppsr_reply.assert_not_called()
    carsplus.alter_payment_status_to_ok.assert_not_called()
    alerter.send_alert.assert_called_once()
    assert "Already in CarsPlus" in alerter.send_alert.call_args.kwargs["subject"]
    monitor.finalize_message.assert_called_once_with(raw.uid, target_folder=cfg.imap_manual_review_folder)


def test_manheim_purchase_confirmation_extraction(tmp_path: Path) -> None:
    import json

    cfg = make_test_config(tmp_path, dry_run=True)
    raw_map = json.loads(Path("vendor_map.example.json").read_text(encoding="utf-8"))
    cfg.apply_vendor_map(raw_map)
    parser = bw.VehicleEmailParser(cfg)
    raw = bw.RawEmail(
        uid="603",
        message_id="<manheim-7475228@example.com>",
        sender="Manheim <noreply@manheim.com.au>",
        subject="SUCCESSFUL PURCHASE CONFIRMATION - Manheim Stock No : 7475228",
        date="Mon, 23 Nov 2026 11:52:06 +1100",
        body_text=(
            "SUCCESSFUL PURCHASE CONFIRMATION\n"
            "Manheim Stock No : 7475228\n"
            "as of 23.11.2026 11.52.06\n"
            "Hi Valley Motor Auctions,\n"
            "Congratulations! We're pleased to let you know that you were successful on the below item in today's Manheim auction.\n"
            "Description:        SUBARU/FORESTER S5/2.5I-PREMIUM (AWD)/SF\n"
            "Sales Text:\n"
            "Rego :              SFM21B\n"
            "VIN :               JF2SK9KL5MG066217\n"
            "Auction No/Lot No:  SGC1183/0268\n"
            "Stock number:       7475228\n"
            "Amount Due :        $ 16,467.41\n"
            "The Amount Due is inclusive of Fees and less any Deposits paid.\n"
            "Your invoice is available in your Manheim (by Cox Automotive) Invoice Payment Portal.\n"
        ),
    )
    v = parser.extract(raw)
    assert v.account_key == "MANHEIMFOWLES"
    assert v.account_type == "DEALER"
    assert v.vin == "JF2SK9KL5MG066217"
    assert v.rego == "SFM21B"
    assert v.year == "2021"
    assert v.make.upper() == "SUBARU"
    assert bw._split_model_for_carsplus(v.model)[0].upper() == "FORESTER"
    assert v.price == "16467.41"
    assert v.has_tax_invoice is False


def test_max_orman_toyota_multi_vehicle_invoice_extraction(tmp_path: Path) -> None:
    import json

    cfg = make_test_config(tmp_path, dry_run=True)
    raw_map = json.loads(Path("vendor_map.example.json").read_text(encoding="utf-8"))
    cfg.apply_vendor_map(raw_map)
    parser = bw.VehicleEmailParser(cfg)
    raw = bw.RawEmail(
        uid="604",
        message_id="<max-orman-wi12000062@example.com>",
        sender="Titles <titles@valleyauctions.com.au>",
        subject="Fw: Wholesale Tax Invoice WI12000062",
        date="Thu, 19 Nov 2026 11:00:00 +1100",
        body_text=(
            "--- PDF ATTACHMENT: WI12000062.pdf ---\n"
            "Max Orman Toyota                    WHOLESALE TAX INVOICE\n"
            "Vehicle Sales                       T 02 6792 2788\n"
            "160 Maitland Street                 sales@maxormantoyota.com.au\n"
            "Narrabri, NSW, 2390                 Customer Copy\n"
            "ABN: 81 000 595 068   ACN: 000 595 068\n"
            "MVDL: 1949            MVRL: 7532\n"
            "INVOICE TO\n"
            "VALLEY MOTOR AUCTIONS PTY LTD\n"
            "DESCRIPTION OF VEHICLE                                REGISTRATION No.  OUR REFERENCE   SALE PRICE\n"
            "TOYOTA KLUGER GX AWD 3.5L PETROL AUTOMATIC            CS36CM            U3505           $7,000.00\n"
            "WAGON 9T87120 003\n"
            "VIN: 5TDBZ3FH90S916847\n"
            "ENGINE: 2GR8392601\n"
            "BUILD DATE: 01/09/18\n"
            "ODO: 232331\n"
            "PPSR: 9333236668330001\n"
            "TOYOTA PRADO GXL 2.8L T DIESEL AUTOMATIC WAGON        930ZAL            U3504           $27,000.00\n"
            "4277430 002\n"
            "VIN: JTEBR3FJ10K135665\n"
            "ENGINE: 1GD8416895\n"
            "BUILD DATE: 01/03/19\n"
            "ODO: 177804\n"
            "PPSR: 9655818642660001\n"
            "TOYOTA LANDCRUISER WAGON SAHARA 4.5L T DIESEL         DYM31V            U3502           $50,000.00\n"
            "AUTOMATIC 5450790 001\n"
            "VIN: JTMHV05J904262565\n"
            "ENGINE: 1VD0448935\n"
            "BUILD DATE: 01/07/18\n"
            "ODO: 297356\n"
            "PPSR: 9850919663470001\n"
            "TOYOTA LANDCRUISER WAGON SAHARA 3.3L DIESEL           DR16TT            U3498           $92,800.00\n"
            "AUTOMATIC 5E55190 001\n"
            "VIN: JTMAA7BJ904004928\n"
            "ENGINE: F33A0006450\n"
            "BUILD DATE: 01/11/21\n"
            "ODO: 116408\n"
            "PPSR: 3326027215760001\n"
            "Balance Payable (Includes GST)                                                          $176,800.00\n"
            "GST Amount                                                                              $16,072.72\n"
            "BASIS OF SETTLEMENT\n"
            "Please remit payment to\n"
            "Name: Max Orman Holdings Pty Ltd\n"
            "BSB: 082-731   Acc No: 925 753 610\n"
        ),
    )
    vehicles = parser.extract_all(raw)
    assert len(vehicles) == 4
    expected = [
        ("5TDBZ3FH90S916847", "CS36CM", "2018", "TOYOTA", "KLUGER", "7000.00"),
        ("JTEBR3FJ10K135665", "930ZAL", "2019", "TOYOTA", "PRADO", "27000.00"),
        ("JTMHV05J904262565", "DYM31V", "2018", "TOYOTA", "LANDCRUISER", "50000.00"),
        ("JTMAA7BJ904004928", "DR16TT", "2021", "TOYOTA", "LANDCRUISER", "92800.00"),
    ]
    for v, (vin, rego, yr, mk, mdl_base, price) in zip(vehicles, expected):
        assert v.account_key == "1949"
        assert v.account_type == "DEALER"
        assert v.has_tax_invoice is True
        assert v.vin == vin
        assert v.rego == rego
        assert v.year == yr
        assert v.make.upper() == mk
        assert bw._split_model_for_carsplus(v.model)[0].upper() == mdl_base
        assert v.price == price

    # Verify RpaWorker processes all 4 vehicles in a single batch workflow
    monitor = MagicMock()
    alerter = MagicMock()
    worker = bw.RpaWorker(config=cfg, monitor=monitor, alerter=alerter, parser=parser)
    outcome = worker.process_email(raw)
    assert outcome.state == "APPROVED_OK_TO_PAY"
    assert "4/4 vehicles" in outcome.summary
    monitor.finalize_message.assert_called_once()


def test_christopher_thornton_consolidated_4_vehicle_invoice(tmp_path: Path) -> None:
    import json

    cfg = make_test_config(tmp_path, dry_run=True)
    raw_map = json.loads(Path("vendor_map.example.json").read_text(encoding="utf-8"))
    cfg.apply_vendor_map(raw_map)
    parser = bw.VehicleEmailParser(cfg)
    raw = bw.RawEmail(
        uid="605",
        message_id="<ct-vma-cons-01@example.com>",
        sender="Titles <titles@valleyauctions.com.au>",
        subject="Fw: TAX INVOICE CT-VMA-CONS-01",
        date="Thu, 04 Dec 2026 11:00:00 +1100",
        body_text=(
            "--- PDF ATTACHMENT: CT-VMA-CONS-01.pdf ---\n"
            "TAX INVOICE\n"
            "CONSOLIDATED VEHICLE SETTLEMENT STATEMENT\n"
            "Invoice Date: 4 December 2026\n"
            "Invoice No: CT-VMA-CONS-01\n"
            "Vehicles Included: 4 Units\n"
            "SELLER / PAYEE                         BILL TO\n"
            "CHRISTOPHER JAMES THORNTON             Valley Motor Auctions Pty Ltd\n"
            "143 GONOO GONOO ROAD                   47 Munibung Road\n"
            "WEST TAMWORTH NSW 2340                 Cardiff NSW 2285\n"
            "ABN: 81 531 730 974\n"
            "Dealer Licence: MD103430\n"
            "VEHICLE SALE SCHEDULE\n"
            "Sale Date   Vehicle Description & Specifications                  Excl. GST     GST (10%)   Total (Inc.)\n"
            "02/11/2026  2018 FORD FOCUS SPORT (5 YR) LZ                       $6,818.18     $681.82     $7,500.00\n"
            "Reg: DC16QZ (NSW) • MTA: 281178 • Colour: SILVER\n"
            "VIN: MPB3XXMXC3JU70890 • Eng: M9DDJU70890 •\n"
            "Odo: 151,605 Kms\n"
            "03/11/2026  2021 LDV T60 PRO (4x4) SK8C MY21                      $11,363.64    $1,136.36   $12,500.00\n"
            "Reg: YJC78B (NSW) • Lot: 342 • MTA: 280532 •\n"
            "Colour: WHITE\n"
            "VIN: LSFAM11A9MA046909 • Eng: R9213015654 •\n"
            "Odo: 134,883 Kms\n"
            "12/11/2026  2020 ISUZU MU-X LS-T (4x4) UC MY19                    $27,727.27    $2,772.73   $30,500.00\n"
            "Reg: GEU08N (NSW) • Lot: 354 • MTA: 281191 •\n"
            "Colour: WHITE\n"
            "VIN: MPAUCS85GKT006954 • Eng: UV1266 • Odo:\n"
            "178,235 Kms\n"
            "03/11/2026  2016 MAZDA MAZDA3 SP25 BN MY17                        $11,818.18    $1,181.82   $13,000.00\n"
            "Reg: DJJ18J (NSW) • MTA: 281458 • Colour: BLUE\n"
            "VIN: JM0BN523810105975 • Eng: PY20812712 • Odo:\n"
            "125,481 Kms\n"
            "REMIT PAYMENT TO                                                  Subtotal (Excl. GST)      $57,727.27\n"
            "Bank: NAB                                                         Total GST (10%)           $5,772.73\n"
            "BSB: 082748                                                       TOTAL AMOUNT DUE          $63,500.00\n"
            "Account Number: 262311108\n"
            "Account Name: CHRISTOPHER JAMES THORNTON\n"
        ),
    )
    vehicles = parser.extract_all(raw)
    assert len(vehicles) == 4
    expected = [
        ("MPB3XXMXC3JU70890", "DC16QZ", "2018", "FORD", "FOCUS", "SILVER", "M9DDJU70890", "7500.00"),
        ("LSFAM11A9MA046909", "YJC78B", "2021", "LDV", "T60", "WHITE", "R9213015654", "12500.00"),
        ("MPAUCS85GKT006954", "GEU08N", "2020", "ISUZU", "MU-X", "WHITE", "UV1266", "30500.00"),
        ("JM0BN523810105975", "DJJ18J", "2016", "MAZDA", "MAZDA3", "BLUE", "PY20812712", "13000.00"),
    ]
    total_sum = 0.0
    for v, (vin, rego, yr, mk, mdl_base, col, eng, price) in zip(vehicles, expected):
        assert v.account_key == "THORNTON35405"
        assert v.account_type == "PRIVATE"
        assert v.invoice_no == "CT-VMA-CONS-01"
        assert v.invoice_total == "63500.00"
        assert v.has_tax_invoice is True
        assert v.vin == vin
        assert v.rego == rego
        assert v.year == yr
        assert v.make.upper() == mk
        assert bw._split_model_for_carsplus(v.model)[0].upper() == mdl_base
        assert v.colour.upper() == col
        assert v.engine_no == eng
        assert v.price == price
        total_sum += float(v.price)
    assert abs(total_sum - 63500.00) < 0.01


def test_parse_all_mtas_from_dialog_text() -> None:
    dlg_text = (
        "carsplus(v3.43.1) - MTA Numbers\n"
        "OK\n"
        " 281830   DC16QZ          2018   FORD     FOCUS    HATCH\n"
        " 281831   YJC78B          2021   LDV      T60      UTILITY\n"
        " 281832   GEU08N          2020   ISUZU    MU-X     WAGON\n"
        " 281833   DJJ18J          2016   MAZDA    MAZDA3   HATCH\n"
    )
    vehicles = [
        bw.VehicleIntake(rego="DC16QZ"),
        bw.VehicleIntake(rego="YJC78B"),
        bw.VehicleIntake(rego="GEU08N"),
        bw.VehicleIntake(rego="DJJ18J"),
    ]
    assert bw.CarsPlusDriver._parse_all_mtas_from_dialog_text(dlg_text, vehicles) == [
        "281830",
        "281831",
        "281832",
        "281833",
    ]


def test_live_multi_vehicle_batch_workflow_mixed_ppsr(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=False)
    monitor = MagicMock()
    alerter = MagicMock()
    carsplus = MagicMock()
    ppsr_portal = MagicMock()
    parser = MagicMock()

    v1 = bw.VehicleIntake(
        vendor_name="Christopher James Thornton",
        account_key="THORNTON35405",
        account_type="PRIVATE",
        vin="MPB3XXMXC3JU70890",
        rego="DC16QZ",
        price="7500.00",
        invoice_no="CT-VMA-CONS-01",
        invoice_total="20000.00",
        has_tax_invoice=True,
    )
    v2 = bw.VehicleIntake(
        vendor_name="Christopher James Thornton",
        account_key="THORNTON35405",
        account_type="PRIVATE",
        vin="LSFAM11A9MA046909",
        rego="YJC78B",
        price="12500.00",
        invoice_no="CT-VMA-CONS-01",
        invoice_total="20000.00",
        has_tax_invoice=True,
    )
    parser.is_vehicle_email.return_value = True
    parser.extract_all.return_value = [v1, v2]

    carsplus.book_pickup_batch.return_value = [
        bw.BookingResult(mta_no="281830", account_key="THORNTON35405"),
        bw.BookingResult(mta_no="281831", account_key="THORNTON35405"),
    ]
    carsplus.create_ppsr_batch_multi.return_value = "49001"
    ppsr_portal.submit_and_verify_batch_multi.return_value = {
        v1.vin: bw.PpsrResult(batch_no="49001", vin=v1.vin, ppsr_status="CLEARED", wovr_status="CLEAR", result_url="http://ppsr/49001", stock_no="281830"),
        v2.vin: bw.PpsrResult(batch_no="49001", vin=v2.vin, ppsr_status="ENCUMBERED", wovr_status="CLEAR", result_url="http://ppsr/49001", stock_no="281831"),
    }

    def _alter_side_effect(
        vehicle: bw.VehicleIntake,
        mta_no: str,
        allow_withhold_save: bool = False,
        keep_open: bool = False,
    ) -> bw.PaymentCheckStatus:
        if allow_withhold_save:
            return bw.PaymentCheckStatus("YES", "YES", "NO", "ENCUMBERED", "WITHHOLD")
        return bw.PaymentCheckStatus("YES", "YES", "NO", "CLEARED", "OK TO PAY")

    carsplus.alter_payment_status_to_ok.side_effect = _alter_side_effect

    worker = bw.RpaWorker(
        config=cfg,
        monitor=monitor,
        alerter=alerter,
        parser=parser,
        carsplus=carsplus,
        ppsr_portal=ppsr_portal,
    )
    raw = _sample_valid_email("<multi-batch-mixed@example.com>")
    outcome = worker.process_email(raw)

    assert outcome.state == "MULTI_VEHICLE_PARTIAL_REVIEW"
    # Step 1, 2a, 2b, 2c each ran ONCE as a batch!
    carsplus.book_pickup_batch.assert_called_once_with([v1, v2])
    carsplus.create_ppsr_batch_multi.assert_called_once_with([v1, v2], ["281830", "281831"])
    ppsr_portal.submit_and_verify_batch_multi.assert_called_once_with("49001", [v1.vin, v2.vin])
    carsplus.sync_ppsr_reply.assert_called_once()
    # Step 3 ran ONCE per vehicle, keeping the window open on vehicle 1 and closing after vehicle 2
    assert carsplus.alter_payment_status_to_ok.call_count == 2
    assert carsplus.alter_payment_status_to_ok.call_args_list[0].kwargs["keep_open"] is True
    assert carsplus.alter_payment_status_to_ok.call_args_list[1].kwargs["keep_open"] is False
    alerter.send_alert.assert_called_once()
    assert "CT-VMA-CONS-01" in alerter.send_alert.call_args.kwargs["subject"]
    assert v2.vin in alerter.send_alert.call_args.kwargs["subject"]
    monitor.finalize_message.assert_called_once_with(raw.uid, target_folder=cfg.imap_manual_review_folder)


def test_playwright_ppsr_portal_multi_vin_batch(tmp_path: Path) -> None:
    import threading
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
    from urllib.parse import parse_qs, urlparse

    vin1 = "MPB3XXMXC3JU70890"
    vin2 = "LSFAM11A9MA046909"
    retrieve_clicks = {"count": 0}

    class MultiVinHandler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args) -> None:
            return

        def do_GET(self) -> None:
            parsed = urlparse(self.path)
            batch_num = parse_qs(parsed.query).get("BatchNum", ["49001"])[0]
            if parsed.path.endswith("/PPSR-Batch.aspx"):
                html = f"""
                <html><body>
                  <form method="POST" action="/PPSR/PPSR-Batch.aspx?BatchNum={batch_num}">
                    <table>
                      <tr><th>Stock</th><th>VIN</th><th>Send</th></tr>
                      <tr><td>281830</td><td>{vin1}</td><td><input type="checkbox" name="s1" /></td></tr>
                      <tr><td>281831</td><td>{vin2}</td><td><input type="checkbox" name="s2" checked /></td></tr>
                    </table>
                    <input type="submit" value="Send Batch" />
                  </form>
                </body></html>
                """
            elif parsed.path.endswith("/PPSRBatchResult.aspx"):
                cert1 = '<a href="/cert1.pdf">View Certificate</a>' if retrieve_clicks["count"] >= 1 else ""
                cert2 = '<a href="/cert2.pdf">View Certificate</a>' if retrieve_clicks["count"] >= 1 else ""
                html = f"""
                <html><body>
                  <form method="POST" action="/PPSR/PPSRBatchResult.aspx?BatchNum={batch_num}">
                    <table>
                      <tr><th>Stock No.</th><th>VIN</th><th>PPSR Status</th><th>WOVR Status</th><th>Filename</th></tr>
                      <tr><td>281830</td><td>{vin1}</td><td>CLEARED</td><td>CLEAR</td><td>{cert1}</td></tr>
                      <tr><td>281831</td><td>{vin2}</td><td>ENCUMBERED</td><td>CLEAR</td><td>{cert2}</td></tr>
                    </table>
                    <input type="submit" value="Retrieve Certificates" />
                  </form>
                </body></html>
                """
            else:
                self.send_response(404)
                self.end_headers()
                return
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(html.encode("utf-8"))

        def do_POST(self) -> None:
            length = int(self.headers.get("Content-Length", "0"))
            _ = self.rfile.read(length)
            parsed = urlparse(self.path)
            batch_num = parse_qs(parsed.query).get("BatchNum", ["49001"])[0]
            if parsed.path.endswith("/PPSRBatchResult.aspx"):
                retrieve_clicks["count"] += 1
            self.send_response(302)
            self.send_header("Location", f"/PPSR/PPSRBatchResult.aspx?BatchNum={batch_num}")
            self.end_headers()

    httpd = ThreadingHTTPServer(("127.0.0.1", 0), MultiVinHandler)
    port = httpd.server_address[1]
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    try:
        cfg = make_test_config(tmp_path, dry_run=False)
        cfg.ppsr_base_url = f"http://127.0.0.1:{port}/PPSR"
        cfg.playwright_headless = True
        driver = bw.PpsrPortalDriver(cfg)

        results = driver.submit_and_verify_batch_multi("49001", [vin1, vin2])
        assert retrieve_clicks["count"] == 1
        assert results[vin1].is_cleared is True
        assert results[vin1].stock_no == "281830"
        assert results[vin2].is_cleared is False
        assert results[vin2].ppsr_status == "ENCUMBERED"
        assert results[vin2].stock_no == "281831"
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_route_b_pickup_only_single_line_parsing(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=True)
    parser = bw.VehicleEmailParser(cfg)
    raw = make_raw_email(
        subject="Pickup",
        body="Tony leahy ford EDA433 ford ranger ute white $10000",
        message_id="<route-b-single@example.com>",
    )
    assert parser.is_vehicle_email(raw) is True
    vehicles = parser.extract_all(raw)
    assert len(vehicles) == 1
    v = vehicles[0]
    assert v.workflow_route == "PICKUP_ONLY"
    assert v.vendor_name == "TONY LEAHY FORD"
    assert v.rego == "EDA433"
    assert v.make == "FORD"
    assert v.model == "RANGER"
    assert v.style == "UTE"
    assert v.colour == "WHITE"
    assert v.price == "10000.00"
    assert v.vin == ""
    assert v.has_tax_invoice is False
    assert v.missing_mandatory_fields(allow_dealer_name_search=True) == []


def test_route_b_pickup_only_multi_vehicle_stops_after_pickups(tmp_path: Path) -> None:
    cfg = make_test_config(tmp_path, dry_run=False)
    monitor = MagicMock()
    alerter = MagicMock()
    carsplus = MagicMock()
    ppsr_portal = MagicMock()

    carsplus.book_pickup_batch.return_value = [
        bw.BookingResult(mta_no="281900", account_key="TONYLEAHY"),
        bw.BookingResult(mta_no="281901", account_key="TONYLEAHY"),
    ]

    worker = bw.RpaWorker(
        config=cfg,
        monitor=monitor,
        alerter=alerter,
        carsplus=carsplus,
        ppsr_portal=ppsr_portal,
    )
    raw = make_raw_email(
        subject="Pickups",
        body=(
            "Tony leahy ford\n"
            "EDA433 ford ranger ute white $10000\n"
            "XYZ789 2021 toyota hilux dual cab silver $25,000\n"
        ),
        message_id="<route-b-multi@example.com>",
    )
    outcome = worker.process_email(raw)

    assert outcome.state == "BOOKED_PICKUP_ONLY"
    assert "Booked in Pickups — Awaiting Invoice/VIN" in outcome.summary
    assert carsplus.book_pickup_batch.call_count == 1
    booked_list = carsplus.book_pickup_batch.call_args.args[0]
    assert len(booked_list) == 2
    assert booked_list[0].vendor_name == "TONY LEAHY FORD"
    assert booked_list[0].rego == "EDA433"
    assert booked_list[0].price == "10000.00"
    assert booked_list[1].vendor_name == "TONY LEAHY FORD"
    assert booked_list[1].rego == "XYZ789"
    assert booked_list[1].year == "2021"
    assert booked_list[1].make == "TOYOTA"
    assert booked_list[1].model == "HILUX"
    assert booked_list[1].style == "DUAL CAB"
    assert booked_list[1].colour == "SILVER"
    assert booked_list[1].price == "25000.00"

    # Strict Route B stop condition: NEVER open PPSR - WOVR or Alter Payment Status
    carsplus.create_ppsr_batch.assert_not_called()
    carsplus.create_ppsr_batch_multi.assert_not_called()
    ppsr_portal.submit_and_verify_batch.assert_not_called()
    ppsr_portal.submit_and_verify_batch_multi.assert_not_called()
    carsplus.sync_ppsr_reply.assert_not_called()
    carsplus.alter_payment_status_to_ok.assert_not_called()
    alerter.send_alert.assert_not_called()
    monitor.finalize_message.assert_called_once_with(raw.uid, target_folder=cfg.imap_processed_folder)


def test_fuzzy_vendor_map_and_search_prefix_fallback(tmp_path: Path) -> None:
    import json

    cfg = make_test_config(tmp_path, dry_run=True)
    raw_map = json.loads(Path("vendor_map.example.json").read_text(encoding="utf-8"))
    cfg.apply_vendor_map(raw_map)
    parser = bw.VehicleEmailParser(cfg)

    # Typo 'tony leah ford' fuzzy-matches 'Tony Leahey Motor Group' -> 11622
    raw = make_raw_email(
        subject="Fw: tony leah ford",
        body="ADR34X ford ranger ute white $10000\nDHJR34D mazda 3 sedan $12000\n",
        message_id="<fuzzy-tony-leah@example.com>",
    )
    vehicles = parser.extract_all(raw)
    assert len(vehicles) == 2
    assert vehicles[0].account_key == "11622"
    assert vehicles[1].account_key == "11622"

    # Unrelated dealer must NOT false-match
    raw_unknown = make_raw_email(
        subject="Pickup",
        body="Sydney Prestige Cars ABC123 ford focus hatch blue $9000",
        message_id="<unknown-dealer@example.com>",
    )
    unknown_vehicles = parser.extract_all(raw_unknown)
    assert len(unknown_vehicles) == 1
    assert unknown_vehicles[0].account_key == ""

    # Progressive CarsPlus Search prefix queries
    queries = bw.CarsPlusDriver._build_account_search_queries("TONY LEAH FORD")
    assert queries == ["TONY LEAH FORD", "TONY LEAH", "TONY LEA"]








