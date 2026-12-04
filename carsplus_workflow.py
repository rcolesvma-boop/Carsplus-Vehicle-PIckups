#!/usr/bin/env python3
"""Modular step-by-step Python workflow functions for CarsPlus v3.43.1 & PPSR-B2G.

Built directly from the Valley Motor Auctions UI map (carsplus_ui_map.txt) and
screen recordings (PICKUP.mp4 / PICK UP 3.mp4):

  1. book_vehicle_pickup()        — Daily Jobs > Pickup > Pickups (Ctrl+U)
  2. create_manual_ppsr_batch()   — Daily Jobs > PPSR - WOVR > New PPSR Batch -> Manual Batch -> MTA -> Add Vehicle -> OK
  3. run_ppsr_portal_check()      — PPSR-B2G portal -> Send Batch -> Retrieve Certificates until 'View Certificate'
  4. refresh_carsplus_ppsr_batch()— CarsPlus 'PPSR - Batch Details' -> Refresh until PDF certificate loads
  5. update_vehicle_payment_status() — Daily Jobs > Payments > Alter Payment Status -> ESC -> MTA -> YES/YES/NO -> Update -> OK

Each step can be imported and called independently or triggered via CLI:
    .\\.venv\\Scripts\\python.exe carsplus_workflow.py --config config.local.env --step payment --mta 281824 --invoice --live
"""

from __future__ import annotations

import argparse
import json
from dataclasses import asdict
from pathlib import Path
from typing import Dict, Optional

from bot_worker import (
    BookingResult,
    CarsPlusDriver,
    PaymentCheckStatus,
    PpsrPortalDriver,
    PpsrResult,
    VehicleIntake,
    WorkerConfig,
    setup_logging,
)


def book_vehicle_pickup(driver: CarsPlusDriver, vehicle: VehicleIntake) -> BookingResult:
    """Step 1: Book a single vehicle into CarsPlus Pickups and return the generated MTA Number."""
    return driver.book_pickup(vehicle)


def create_manual_ppsr_batch(
    driver: CarsPlusDriver,
    mta_no: str,
    vehicle: Optional[VehicleIntake] = None,
) -> str:
    """Step 2a: Open New PPSR Batch -> Manual Batch -> enter MTA Number -> Add Vehicle -> OK -> return BatchNum."""
    intake = vehicle or VehicleIntake()
    return driver.create_ppsr_batch(intake, mta_no)


def run_ppsr_portal_check(
    portal: PpsrPortalDriver,
    batch_no: str,
    vin: str,
) -> PpsrResult:
    """Step 2b: Open PPSR-Batch.aspx?BatchNum=<N>, Send Batch, click Retrieve Certificates until 'View Certificate' appears."""
    return portal.submit_and_verify_batch(batch_no, vin)


def refresh_carsplus_ppsr_batch(
    driver: CarsPlusDriver,
    batch_no: str,
    mta_no: str,
    vehicle: Optional[VehicleIntake] = None,
) -> bool:
    """Step 2c: Click Refresh on CarsPlus 'PPSR - Batch Details' until Print Certificates enables (PDF synced)."""
    intake = vehicle or VehicleIntake()
    return driver.sync_ppsr_reply(batch_no, intake, mta_no)


def update_vehicle_payment_status(
    driver: CarsPlusDriver,
    vehicle: VehicleIntake,
    mta_no: str,
    ppsr_cleared: bool = True,
) -> PaymentCheckStatus:
    """Step 3: Open Alter Payment Status -> ESC -> enter MTA -> set Tax Invoice / Stat Dec / Dispute -> Update -> OK.

    When ``ppsr_cleared`` is False (e.g. ENCUMBERED), statutory document flags are still recorded
    via Update + OK while CarsPlus keeps Payment Status as WITHHOLD.
    """
    return driver.alter_payment_status_to_ok(
        vehicle=vehicle,
        mta_no=mta_no,
        allow_withhold_save=not ppsr_cleared,
    )


def run_full_vehicle_workflow(
    carsplus: CarsPlusDriver,
    portal: PpsrPortalDriver,
    vehicle: VehicleIntake,
) -> Dict[str, object]:
    """Run all 5 modular steps end-to-end for a single VehicleIntake."""
    booking = book_vehicle_pickup(carsplus, vehicle)
    batch_no = create_manual_ppsr_batch(carsplus, booking.mta_no, vehicle)
    ppsr = run_ppsr_portal_check(portal, batch_no, vehicle.vin)
    if ppsr.stock_no:
        booking.mta_no = ppsr.stock_no
    refresh_carsplus_ppsr_batch(carsplus, ppsr.batch_no, booking.mta_no, vehicle)
    payment = update_vehicle_payment_status(
        carsplus,
        vehicle,
        booking.mta_no,
        ppsr_cleared=ppsr.is_cleared,
    )
    return {
        "booking": asdict(booking),
        "ppsr": asdict(ppsr),
        "payment": asdict(payment),
        "approved_ok_to_pay": bool(ppsr.is_cleared and payment.is_compliant),
    }


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Run individual modular CarsPlus workflow steps.")
    parser.add_argument("--config", type=Path, default=Path("config.local.env"))
    parser.add_argument("--live", action="store_true", help="Execute live against CarsPlus/PPSR (default: dry-run).")
    parser.add_argument(
        "--step",
        required=True,
        choices=("pickup", "ppsr-batch", "ppsr-portal", "ppsr-refresh", "payment", "all"),
    )
    parser.add_argument("--account-key", default="")
    parser.add_argument("--account-type", default="", help="Optional CarsPlus Account Type override (e.g. PRIVATE or DEALER).")
    parser.add_argument("--vendor", default="")
    parser.add_argument("--mta", default="")
    parser.add_argument("--batch", default="")
    parser.add_argument("--vin", default="")
    parser.add_argument("--rego", default="")
    parser.add_argument("--year", default="")
    parser.add_argument("--make", default="")
    parser.add_argument("--model", default="")
    parser.add_argument("--style", default="")
    parser.add_argument("--colour", default="")
    parser.add_argument("--price", default="")
    parser.add_argument("--invoice", action="store_true", help="Set Tax Invoice Received = YES (came from invoice).")
    parser.add_argument("--encumbered", action="store_true", help="Indicate PPSR is not cleared (save docs with WITHHOLD).")
    args = parser.parse_args(argv)

    cfg = WorkerConfig.from_env_file(args.config)
    cfg.dry_run = not args.live
    setup_logging(cfg.log_dir, cfg.log_level)

    vehicle = VehicleIntake(
        vendor_name=args.vendor,
        account_key=args.account_key,
        account_type=args.account_type,
        vin=args.vin,
        rego=args.rego,
        year=args.year,
        make=args.make,
        model=args.model,
        style=args.style,
        colour=args.colour,
        price=args.price,
        has_tax_invoice=args.invoice,
    )
    carsplus = CarsPlusDriver(cfg)
    portal = PpsrPortalDriver(cfg)

    if args.step == "pickup":
        res = asdict(book_vehicle_pickup(carsplus, vehicle))
    elif args.step == "ppsr-batch":
        res = {"batch_no": create_manual_ppsr_batch(carsplus, args.mta, vehicle)}
    elif args.step == "ppsr-portal":
        res = asdict(run_ppsr_portal_check(portal, args.batch, args.vin))
    elif args.step == "ppsr-refresh":
        res = {"synced": refresh_carsplus_ppsr_batch(carsplus, args.batch, args.mta, vehicle)}
    elif args.step == "payment":
        res = asdict(update_vehicle_payment_status(carsplus, vehicle, args.mta, ppsr_cleared=not args.encumbered))
    else:
        res = run_full_vehicle_workflow(carsplus, portal, vehicle)

    print(json.dumps(res, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
