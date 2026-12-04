# CarsPlus v3.43.1 — UI Tree & Automation Map

Generated from live Win32/UIA inspection ([carsplus_ui_map.txt](carsplus_ui_map.txt)) and verified screen recordings (`PICKUP.mp4`, `PICK UP 3.mp4`) for **CarsPlus - Valley Motor Auctions Pty Ltd - v3.43.1** (`ThunderRT6MDIForm`).

---

## 1. Main Shell Hierarchy

```text
CarsPlus - Valley Motor Auctions Pty Ltd - v3.43.1   [Window | ThunderRT6MDIForm]
├── TitleBar                                         [Minimize | Restore | Close]
├── MenuBar ('Application')                          [9 Top-Level Menus — see Section 2]
│   ├── File
│   ├── Daily Jobs                                   ★ Primary RPA automation workflows
│   ├── Desks
│   ├── Enquiry
│   ├── Reports
│   ├── Special Jobs
│   ├── View
│   ├── Window
│   └── Help
├── Toolbar ('ToolbarWndClass' / 'ToolbarWindow32')  [16 Quick-Action Buttons]
│   ├── Print Reports
│   ├── Print Current Form
│   ├── Cut | Copy | Paste | Undo
│   ├── Find (F2)
│   ├── Related Tasks (F12)
│   ├── Sort Ascending (F5) | Sort Descending (F6)
│   ├── Redbook (F9)
│   ├── Send Vehicles to Internet
│   ├── Vehicle Summary
│   ├── Description Comprehensive
│   ├── Account Enquiry
│   └── Vehicle Tracking
├── Workspace ('MDIClient', auto_id='3244')          [Active MDI Child Forms — see Section 3]
│   ├── Pickups                                      (Daily Jobs → Pickup → Pickups, Ctrl+U)
│   ├── Search                                       (F2 from Account Key / Dealer lookup)
│   ├── Vehicle - PPSR - Create Batch                (Daily Jobs → PPSR - WOVR → New PPSR Batch)
│   ├── PPSR - Batch Details                         (Auto-opened after Create Batch / View PPSR Batch)
│   ├── Alter Payment Status - Select / Change       (Daily Jobs → Payments → Alter Payment Status)
│   └── Change Account - Update PRIVATE / DEALER     (File → Accounts → Change Account)
└── StatusBar ('StatusBarWndClass')                  [7 Status Panes]
```

---

## 2. Complete Menu Tree (Win32 Menu IDs & Hotkeys)

```text
Application MenuBar
├── File
│   ├── Accounts
│   │   ├── Bidder Registrations                     (id=3)
│   │   ├── New Account                              (id=4)
│   │   ├── Change Account                           (id=5)   ★ Account Type / Account Key reference
│   │   ├── Account Contact Categories               (id=7)
│   │   ├── Customer Sources                         (id=8)
│   │   └── Market Groups                            (id=9)
│   ├── Vehicles
│   │   ├── Description Comprehensive                (id=11)
│   │   ├── Description                              (id=12)
│   │   ├── Police Book                              (id=13)
│   │   ├── Catalogue Description                    (id=14)
│   │   ├── Rectification Costs                      (id=15)
│   │   ├── Off Site Inspection                      (id=16)
│   │   ├── Release Status                           (id=17)
│   │   ├── Reserve                                  (id=18)
│   │   ├── Road Test                                (id=19)
│   │   ├── SGIO Date                                (id=20)
│   │   ├── Tracking                                 (id=21)
│   │   ├── Vendor Details                           (id=22)
│   │   ├── Payouts                                  (id=23)  [DISABLED]
│   │   ├── Ready for Sale                           (id=24)
│   │   ├── Undo                                     (id=25)
│   │   ├── Glasses Guide Valuation                  (id=26)
│   │   ├── Personal Property                        (id=27)
│   │   └── Takata Recall                            (id=28)
│   ├── Operations
│   │   ├── Buyers and Salespersons (Ctrl+B)         (id=30)
│   │   ├── Sites
│   │   │   ├── New Delivery or Pickup Address       (id=32)
│   │   │   └── Change Delivery or Pickup Address    (id=33)
│   │   ├── Transport Areas (Ctrl+T)                 (id=34)
│   │   ├── Location                                 (id=35)
│   │   ├── Lot Fee                                  (id=36)  [DISABLED]
│   │   ├── After Market Sales items                 (id=38)
│   │   ├── Branch Transfer                          (id=39)  [DISABLED]
│   │   ├── Glasses Code → Add New (id=41) | Change (id=42)
│   │   ├── Extras Codes                             (id=43)
│   │   ├── Damage Codes                             (id=44)
│   │   ├── Handheld Test Notes                      (id=45)
│   │   └── Inspection Rates Matrix                  (id=46)
│   ├── Chart Of Accounts
│   │   ├── Add new Account                          (id=48)  [DISABLED]
│   │   ├── Change Account                           (id=49)
│   │   ├── Ledger Sections                          (id=50)
│   │   └── Transaction Type                         (id=51)
│   └── Exit                                         (id=53)
│
├── Daily Jobs                                       ★ AUTOMATED RPA WORKFLOWS
│   ├── Pickup
│   │   ├── Pickups (Ctrl+U)                         (id=56)  ★ Step 1 — Book Vehicle
│   │   ├── Pickup - Comprehensive                   (id=57)
│   │   ├── Purchase Price Adjustment                (id=59)
│   │   ├── Purchase Price GST Adjustment            (id=60)
│   │   ├── Purchase Price Adjustment Import         (id=61)
│   │   └── Return to Vendor                         (id=62)
│   ├── Sales
│   │   ├── Auction Sales (id=64) | Auction Cashier (id=65)
│   │   ├── Customer Sales (id=66) | Wholesale Sales (id=67)
│   │   ├── Adjustment (id=69) | Reversal (id=70)
│   │   ├── Change Salesperson / Buyer               (id=71)
│   │   ├── Finance Invoice (id=72) | Invoice Re-charge Costs (id=73)
│   │   └── After Market Sales (id=74) | Adjust Invoice Date (id=75)
│   ├── PPSR - WOVR
│   │   ├── New PPSR Batch                           (id=77)  ★ Step 2a — Manual Batch by MTA
│   │   ├── View PPSR Batch                          (id=78)  ★ Step 2c — Refresh / Print Certs
│   │   ├── Process REVS Reply                       (id=79)
│   │   └── Manual Update PPSR \ WOVR                (id=80)
│   ├── Receipts
│   │   ├── Receipts (Ctrl+R) (id=82) | Reverse Receipt (id=83)
│   │   └── Reverse G/L Receipt (id=84) | Trust Banking Date (id=85)
│   ├── Payments
│   │   ├── Payments (Ctrl+P) (id=87) | Reverse Payment (id=88) | Reverse G/L Payment (id=89)
│   │   ├── Alter Payment Status                     (id=90)  ★ Step 3 — Update Payment Gate
│   │   ├── Net to Vendor (id=91) | Email Remittance Advices (id=92)
│   │   └── Trust Auction Payments                   (id=94)
│   ├── Journals
│   │   └── Contras (96) | Creditors Vehicles (97) | Creditors Sundry (98) | Debtors (99) |
│   │       General Ledger (100) | Purchase (101) | Sale (102) | Write Arounds (103)
│   ├── Catalogue → New Catalogue (105) | Change Catalogue (106)
│   ├── Auction → Run Auction (109) | Submits (110) | Batch Dealer Invoices (111)
│   ├── Suppliers → OnCosts (113) | Suppliers Invoices (114) | Import (115) | New PO (117) | Change PO (118)
│   ├── Bank Reconciliation (119) | AutoFleet (126) | New Repossessions (131)
│   ├── Sales Leads → Followups (128) | New Lead (129) | Car Buyers (130)
│   └── VIC Roads → Acquisition Notices (133) | New Plate Return Batch (134) | Plate Refunds (135)
│
├── Desks
│   ├── Transport (147) | Rectification (148) | Operations (149) | Account Manager (150)
│   ├── Debtors (153) | Sundry Creditors (154) | Trust Payment (156) | General Payment (157)
│   ├── Ledger Balances (158) | Sales Desk (159) | Fixed Price Sales (165)
│   └── Marketing → Marketing (161) | Match a Catalogue to dealer profiles (164)
│
├── Enquiry
│   ├── Account → Name and Address (168) | Manager (169) | Postal Address (170) | Account Details (171) |
│   │             Consignment Fees (172) | Contacts (173) | Receipts (175) | Payments (176) |
│   │             Debtors (177) | Creditors (178) | Unapplied (179)
│   ├── Motor Vehicle → Summary (181) | Description (182) | Police Book (183) | Catalogue Description (184) |
│   │                   Road Test (185) | Vendor Details (186) | PPSR Details (187) | Rectifications (188) |
│   │                   Gatepass (189) | Vehicle Creditor (191) | Debtor (192) | Trust Ledger (193) |
│   │                   On Costs (194) | Vehicle Log (195) | Tracking (196) | Stock Card (197) | Diary (198)
│   ├── Catalogue (199) | Vehicles in Stock (200) | Stock Enquiry (201) | Vehicle Sale Prices (202)
│   ├── General Ledger → Payments (204) | Receipts (205) | Transactions (206)
│   └── Redbook (207) | Rectification - Contractor (208) | Progress (209) | PO (210) | Suppliers Invoice (211)
│
├── Reports
│   ├── Print Reports (213) | Financial Reports (214) | Stock Reports (215)
│   ├── Fleet/Consignment → Pre-Auction (217) | Post-Auction (218) | Payment Advice (219) | Vehicle in Stock (220)
│   └── Invoices (221) | Form 7 (222) | Re-print Gate Passes (225) | Print Statutory Reports (226)
│
├── Special Jobs
│   ├── Printer Setup (232) | Email Progress (234) | RTV Oncosts (235) | Vehicle Trust Ledger Status (236)
│   ├── Category Settings (237) | Create Stocktake List (238)
│   ├── Report Maintenance → New (240) | Change (241) | Change Report Security Group (242)
│   ├── Options → CarsPlus Control (246) | Automatic Oncost - Sales (247) | Background Image (249) | Quick Search (250)
│   ├── De-activate Account (251) | Change Account Code (252) | Change Password Details (253)
│   └── Users → Add New User (255) | Change User (256) | Delete User (257) | Current User Settings (258)
│
├── View → Session Info (265) | Toolbar (267) | Status Bar (268)
├── Window → Cascade (270) | Tile Horizontal (271) | Tile Vertical (272) | Arrange Icons (273)
└── Help → Help Desk (275) | Current Release Notes (276) | About CarsPlus... (278)
```

---

## 3. Automated MDI Child Window & Control Trees

### Step 1 — `Pickups` (`Daily Jobs → Pickup → Pickups`, `Ctrl+U`)
```text
Pickups                                              [ThunderRT6FormDC]
├── Header Fields
│   ├── Account Type                                 [ComboBox | rel_x=91, rel_y=33]   -> DEALER or PRIVATE
│   ├── Division                                     [ComboBox | rel_x=91, rel_y=55]   -> VEHICLES
│   ├── Category                                     [ComboBox | rel_x=91, rel_y=77]   -> VEHICLE
│   ├── Purch./Cons.                                 [ComboBox | rel_x=295, rel_y=33]  -> PURCHASE
│   └── Account Key                                  [AfxOleControl42 | rel_x=295, rel_y=55]
│       └── Search (F2)                              [Modal Dialog]
│           ├── Find By                              [ComboBox | rel_x=88, rel_y=49]   -> Dealers by Name
│           ├── Name                                 [Edit / AfxOleControl42 | rel_x=88, rel_y=75]
│           ├── Refresh                              [Button]
│           ├── Results Grid                         [TG60.ApexGridOleDB32.20]
│           └── OK                                   [Button]
├── Tab Control                                      [SSTabCtlWndClass | rel_x=9, rel_y=103]
│   ├── Tab 0: Collection Details                    (contains small 181x76 Code|Desc ApexGrid — ignored)
│   └── Tab 1: Vehicle Details
│       └── Vehicle Grid                             [TG60.ApexGridOleDB32.20 | w>=400, h>=120]
│           └── Row 1 (click +45px, +44px)           16 columns (TAB across; ENTER accepts Model dropdown):
│               1.Rego | 2.Year | 3.Make | 4.Model(dropdown) | 5.Style | 6.Colour | 7.Price |
│               8.TransportCost | 9.ArrivalInstructions | 10.UnregisteredCode | 11.VIN |
│               12.EngineNo | 13.Detail | 14.State | 15.RegExpiry | 16.FixedPrice -> TAB updates Total
├── Action Buttons
│   ├── OK                                           [ThunderRT6CommandButton | cid=4]
│   └── Cancel                                       [ThunderRT6CommandButton | cid=3]
└── Post-Save Popups (#32770)
    ├── Prior-Vehicle Warning ("processed before with MTA No...") -> OK
    ├── Missing Crystal Report ("Report Key RP805 ... could not be found") -> OK
    └── MTA Numbers Dialog ("carsplus(v3.43.1) - MTA Numbers") -> parse numeric MTA -> OK
```

### Step 2a — `Vehicle - PPSR - Create Batch` (`Daily Jobs → PPSR - WOVR → New PPSR Batch`)
```text
Vehicle - PPSR - Create Batch                        [ThunderRT6FormDC | 869x519]
├── Mode Buttons
│   ├── Manual Batch                                 [Button | title_re=".*Manual Batch.*"]  ★ Primary
│   │   ├── MTA Number                               [AfxOleControl42 | rel_x=108, rel_y=126]
│   │   └── Add Vehicle                              [Button | title_re=".*Add Vehicle.*"]
│   └── Automatic Batch (fallback)
│       ├── Batch Type                               [ComboBox | rel_x=23, rel_y=122]  -> ITEMS RECEIVED
│       └── Get Batch                                [ThunderRT6CommandButton | cid=5]
├── Vehicle List Grid                                [TG60.ApexGridOleDB32.20]
├── Batch No.                                        [AfxOleControl42 | rel_x=29, rel_y=547]
└── Action Buttons
    ├── OK                                           [ThunderRT6CommandButton | cid=13] -> launches PPSR browser tab (?BatchNum=<N>)
    └── Cancel                                       [ThunderRT6CommandButton | cid=12]
```

### Step 2c — `PPSR - Batch Details` (`View PPSR Batch` / auto-opened after Step 2a)
```text
PPSR - Batch Details                                 [ThunderRT6FormDC]
├── Batch No.                                        [Read-only — DO NOT overwrite]
├── Results Grid                                     [TG60.ApexGridOleDB32.20 | View Cert PDF icon]
├── Refresh                                          [Button | poll until Print Certificates enables]
├── Print Certificates                               [Button | enabled == PDF certificate synced]
└── Cancel                                           [Button | up to 2 clicks to clear & close]
```

### Step 3 — `Alter Payment Status - Select` / `Change` (`Daily Jobs → Payments → Alter Payment Status`)
```text
Alter Payment Status - Select / Change               [ThunderRT6FormDC]
├── Reset / Lookup (press ESC if auto-populated with previous vehicle)
│   ├── MTA Number                                   [AfxOleControl42 | rel_x=21, rel_y=57]  -> type MTA + TAB
│   ├── Rego                                         [AfxOleControl42 | rel_x=164, rel_y=57]
│   └── VIN                                          [AfxOleControl42 | rel_x=342, rel_y=56]
├── Compliance Dropdowns
│   ├── Tax Invoice \ Statutory Documents Received   [ComboBox | rel_x=413, rel_y=160]  -> YES (invoice) / NO (email body)
│   ├── Stat Dec Received                            [ComboBox | rel_x=413, rel_y=186]  -> YES
│   ├── Dispute                                      [ComboBox | rel_x=413, rel_y=211]  -> NO
│   └── PPSR Status                                  [ComboBox | rel_x=413, rel_y=235]  -> READ-ONLY (never overwrite)
├── Payment Status Indicator                         [Windowless VB6 Label | rel_x=175, rel_y=320] (WITHHOLD / OK TO PAY)
└── Action Buttons
    ├── Update                                       [ThunderRT6CommandButton | cid=4]
    ├── OK                                           [ThunderRT6CommandButton | cid=9]
    └── Cancel                                       [ThunderRT6CommandButton | cid=8]
```

---

## 4. Capturing Additional Screens Live on Windows

To dump the exact UI tree of **any** open CarsPlus screen on Windows:
1. Open the target screen inside CarsPlus (e.g. `Pickups`, `Change Account`, `Auction Sales`).
2. Run:
   ```cmd
   .\.venv\Scripts\python.exe inspect_carsplus_uia.py --output carsplus_screen_tree.txt
   ```
