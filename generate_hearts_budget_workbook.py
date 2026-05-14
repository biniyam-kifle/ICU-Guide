from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


OUTPUT_PATH = Path("deliverables/HEARTS_Regional_Hub_Pilot_Budget_Review.xlsx")


@dataclass(frozen=True)
class BudgetRow:
    category: str
    item: str
    qty_calc: str
    unit_rate: float | None
    months: str
    total: float
    source: str
    notes: str


def usd(value: float | int) -> float:
    return float(value)


base_capex = [
    BudgetRow(
        "Original V1 - CapEx",
        "Project vehicle (Hardtop Land Cruiser/Hilux)",
        "1 vehicle",
        76000,
        "One-time",
        76000,
        "V1",
        "Essential for regional deployment, supervision, equipment movement, and field safety.",
    ),
    BudgetRow(
        "Original V1 - CapEx",
        "Supervisor laptops (Core i7)",
        "5 laptops",
        880,
        "One-time",
        4400,
        "V1",
        "For 4 ICT specialists and 1 lead supervisor.",
    ),
    BudgetRow(
        "Original V1 - CapEx",
        "Dispatcher workstations / desktops",
        "7 workstations",
        680,
        "One-time",
        4760,
        "V1",
        "Dedicated workstations for the 7-person dispatch team.",
    ),
    BudgetRow(
        "Original V1 - CapEx",
        "Samsung Galaxy tablets (LTE enabled)",
        "20 tablets",
        360,
        "One-time",
        7200,
        "V1",
        "For 15-20 drivers/paramedics for tracking, dispatch acknowledgement, and offline capture.",
    ),
    BudgetRow(
        "Original V1 - CapEx",
        "High-capacity power banks (20,000 mAh+)",
        "20 units",
        36,
        "One-time",
        720,
        "V1 corrected",
        "PDF extraction appears malformed; treated as 20 units x USD 36 = USD 720.",
    ),
    BudgetRow(
        "Original V1 - CapEx",
        "Office furniture and setup",
        "Bulk setup",
        2800,
        "One-time",
        2800,
        "V1",
        "Ergonomic desks, chairs, and basic networking cabinet setup.",
    ),
    BudgetRow(
        "Original V1 - CapEx",
        "Backup power / heavy-duty UPS",
        "1 unit",
        2000,
        "One-time",
        2000,
        "V1",
        "Keeps dispatch desks, router, and core network online during outages.",
    ),
    BudgetRow(
        "Original V1 - CapEx",
        "Heavy-duty backup generator",
        "1 generator",
        5200,
        "One-time",
        5200,
        "V1",
        "Power redundancy for remote regional hub continuity.",
    ),
]


call_center_additions = [
    BudgetRow(
        "Additional call center setup - CapEx",
        "Dual monitors for dispatch seats",
        "14 monitors (2 per dispatcher)",
        160,
        "One-time",
        2240,
        "Added",
        "Supports map view, case queue, call notes, and vehicle tracking side by side.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Noise-cancelling headsets with microphones",
        "10 units (7 seats + 3 spares)",
        95,
        "One-time",
        950,
        "Added",
        "Required for call quality, IVR/softphone use, and noisy dispatch rooms.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "VoIP/SIP desk phones or certified softphone devices",
        "8 seats",
        110,
        "One-time",
        880,
        "Added",
        "Fallback to physical/approved telephony device if headset softphone fails.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Large wall display / smart TV",
        "1 display",
        900,
        "One-time",
        900,
        "Added",
        "Live queue, active incidents, ambulance location, and KPI dashboard visibility.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Business firewall/router",
        "1 unit",
        650,
        "One-time",
        650,
        "Added",
        "VPN, firewall rules, dual-WAN failover, and secure cloud access.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Managed PoE network switch",
        "1 switch",
        550,
        "One-time",
        550,
        "Added",
        "Stable wired network for dispatch seats, phones, APs, and wall display.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Wi-Fi access points",
        "2 access points",
        180,
        "One-time",
        360,
        "Added",
        "Controlled Wi-Fi for tablets, supervisors, training, and visitor access.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Cat6 cabling, patch panel, rack, and installation",
        "Bulk installation",
        1500,
        "One-time",
        1500,
        "Added",
        "Covers structured cabling and cable management not itemized in the draft.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Local NAS backup appliance",
        "1 appliance",
        1200,
        "One-time",
        1200,
        "Added",
        "Local copy of critical exports and recordings; complements cloud backup.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Encrypted external backup drives",
        "2 drives",
        180,
        "One-time",
        360,
        "Added",
        "Offline backup rotation for key exports and handover artifacts.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Printer/scanner",
        "1 unit",
        450,
        "One-time",
        450,
        "Added",
        "For SOPs, signed attendance sheets, handover forms, and incident paperwork.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "CCTV and access control",
        "Bulk setup",
        1600,
        "One-time",
        1600,
        "Added",
        "Protects dispatch room, devices, call records, and controlled data access.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Fire extinguisher, first aid kit, and safety signage",
        "Bulk setup",
        500,
        "One-time",
        500,
        "Added",
        "Basic facility safety requirement for a 24/7 operations room.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Air conditioning, electrical stabilization, and surge protection",
        "Bulk setup",
        2200,
        "One-time",
        2200,
        "Added",
        "Protects network, servers/NAS, and operator comfort during long shifts.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Tablet mounts and vehicle chargers",
        "20 vehicles/devices",
        45,
        "One-time",
        900,
        "Added",
        "Keeps driver tablets visible, powered, and safer during dispatch trips.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Spare LTE tablets",
        "2 tablets",
        360,
        "One-time",
        720,
        "Added",
        "Operational spares for damaged/lost devices without stopping service.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Portable radios / walkie-talkies",
        "20 radios",
        80,
        "One-time",
        1600,
        "Added",
        "Local fallback communication where mobile data or voice coverage is weak.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Radio base charger / dispatch base set",
        "1 set",
        350,
        "One-time",
        350,
        "Added",
        "Dispatch room charging/base equipment for portable radios.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Projector and projection screen",
        "1 set",
        950,
        "One-time",
        950,
        "Added",
        "For training, SOP walkthroughs, and stakeholder demonstrations.",
    ),
    BudgetRow(
        "Additional call center setup - CapEx",
        "Whiteboards and stationery startup pack",
        "Bulk setup",
        400,
        "One-time",
        400,
        "Added",
        "Shift planning, escalation board, labels, and operating supplies.",
    ),
]


base_opex = [
    BudgetRow("Original V1 - OpEx", "Office space rent", "USD 720/month", 720, "9", 6480, "V1", "Secure facility for dispatch environment."),
    BudgetRow("Original V1 - OpEx", "Dedicated office fiber internet (primary)", "USD 280/month", 280, "9", 2520, "V1", "Primary enterprise bandwidth for cloud sync and call-center operations."),
    BudgetRow("Original V1 - OpEx", "Backup 4G/LTE router and data line (secondary)", "USD 120/month", 120, "9", 1080, "V1", "Automatic failover data line to prevent network downtime."),
    BudgetRow("Original V1 - OpEx", "Driver tablet SIM cards and data", "20 tablets, USD 160/month total", 160, "9", 1440, "V1", "Monthly field tablet data packages."),
    BudgetRow("Original V1 - OpEx", "Vehicle fuel and maintenance allowance", "USD 400/month", 400, "9", 3600, "V1", "Field travel, supervision, and vehicle upkeep."),
    BudgetRow("Original V1 - OpEx", "Office utilities and consumables", "USD 120/month", 120, "9", 1080, "V1", "Generator fuel, utilities, and administrative supplies."),
]


cloud_and_software = [
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Production application servers", "2 cloud VMs", 120, "9", 2160, "Added", "Two production nodes for API/web redundancy."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Background worker / job queue server", "1 cloud VM", 90, "9", 810, "Added", "Runs dispatch jobs, SMS retry queue, notifications, and synchronization tasks."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Managed PostgreSQL database", "1 managed database", 320, "9", 2880, "Added", "Primary relational database with automated backups."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Managed Redis/cache or queue service", "1 managed service", 90, "9", 810, "Added", "Queueing, caching, and real-time dispatch state handling."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Load balancer and static public IP", "1 service", 45, "9", 405, "Added", "Stable public endpoint, failover routing, and SSL termination support."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Object storage for backups, logs, and call attachments", "1 storage bucket set", 120, "9", 1080, "Added", "Stores exports, audit logs, recordings, and system backups."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Staging/UAT environment", "1 smaller environment", 220, "9", 1980, "Added", "Safe testing for partner integration and release validation."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Cloud support plan", "1 plan", 120, "9", 1080, "Added", "Access to cloud provider support for production incidents."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Domain name and managed DNS", "1 domain/DNS plan", 80, "Annual", 80, "Added", "Public/admin access, email identity, and API endpoints."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Google Workspace or Microsoft 365", "12 users x USD 7/month", 7, "9", 756, "Added", "Dispatch center email, shared drive, meeting, and identity accounts."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Endpoint security / antivirus", "14 computers x USD 5/month", 5, "9", 630, "Added", "Protects laptops and dispatch workstations."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Mobile device management (MDM)", "22 tablets x USD 4/month", 4, "9", 792, "Added", "Locks, tracks, configures, and remotely wipes driver tablets and spares."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Remote desktop / support tool", "1 center license", 80, "9", 720, "Added", "Remote support by HEARTS technical team without travel."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Monitoring and error tracking", "Grafana/Uptime Robot/Sentry bundle", 180, "9", 1620, "Added", "Uptime, API, CPU/memory, error, and notification monitoring."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Call-center PBX/IVR/SIP trunk", "1 center subscription", 250, "9", 2250, "Added", "Call queues, routing, IVR, extensions, recordings, and dispatch softphones."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Toll-free or emergency short-code rental and call plan", "1 number/short code", 350, "9", 3150, "Added", "Public caller access and predictable monthly voice budget."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "SMS gateway fallback usage", "10,000 SMS/month x USD 0.035", 0.035, "9", 3150, "Added", "Offline-first fallback for dispatch, status updates, and escalation alerts."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "SMS gateway setup and sender registration", "1 setup", 400, "One-time", 400, "Added", "One-time aggregator/sender approval and integration setup."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "USSD short-code session package", "1 package", 450, "9", 4050, "Added", "Allows incident intake/status flows from basic phones when apps/data fail."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "USSD setup and telecom approval", "1 setup", 1000, "One-time", 1000, "Added", "One-time USSD code configuration, testing, and aggregator onboarding."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Maps, geocoding, and routing API", "1 API subscription", 200, "9", 1800, "Added", "Geocoding, route ETA, nearest ambulance matching, and map visualization."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "AI transcription/NLP decision-support usage", "1 usage pool", 500, "9", 4500, "Added", "Voice-to-text, text classification, triage suggestions, and dispatch recommendations."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Email notification service", "1 service", 60, "9", 540, "Added", "System alerts, reports, password notifications, and partner updates."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Helpdesk/ticketing tool", "1 team plan", 80, "9", 720, "Added", "Tracks partner issues, SLA responses, warranty tickets, and change requests."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Call recording storage allowance", "1 storage pool", 100, "9", 900, "Added", "Retention buffer for quality review and dispute resolution."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Driver voice airtime fallback", "20 drivers x USD 10/month", 10, "9", 1800, "Added", "Driver phone-call fallback if mobile data or app notification is unavailable."),
    BudgetRow("Cloud hosting and subscriptions - OpEx", "Security and privacy review", "1 review", 2500, "One-time", 2500, "Added", "Lightweight review of access control, data retention, logs, and production exposure."),
]


travel_lodging = [
    BudgetRow("Original V1 - Travel, lodging, and per diem", "Hotel accommodation", "5 persons x 270 nights", 50, "9 months", 67500, "V1", "Continuous secure lodging at regional business rates."),
    BudgetRow("Original V1 - Travel, lodging, and per diem", "Team field per diems", "5 persons x 270 days", 24, "9 months", 32400, "V1", "Meals and incidentals for the 5-person core field team."),
    BudgetRow("Original V1 - Travel, lodging, and per diem", "Roundtrip flights (Addis <-> Jijiga)", "5 persons x 6 visits", 72, "6 visits", 2160, "V1", "Travel for rotation, auditing, and milestones."),
]


training_ops = [
    BudgetRow("Original V1 - Training operations", "Training venue rental and catering", "27 trainees x 5 days", 20, "One-time", 2700, "V1", "Workshop facilities and meals for 7 dispatchers and 20 drivers."),
    BudgetRow("Original V1 - Training operations", "Training participants' per diem allowance", "27 trainees x 5 days", 12, "One-time", 1620, "V1 corrected typo", "Attendance and local transit allowance during 5-day technical deployment."),
    BudgetRow("Original V1 - Training operations", "Printed modules and laminated SOP manuals", "Bulk setup", 960, "One-time", 960, "V1", "Workflow guides and quick-reference driver kits."),
]


additional_logistics_training = [
    BudgetRow("Additional logistics and training - Direct cost", "Equipment freight, delivery, and installation logistics", "Bulk movement/setup", 2500, "One-time", 2500, "Added", "Covers transport of workstations, displays, network devices, power equipment, and training equipment."),
    BudgetRow("Additional logistics and training - Direct cost", "Local transport during setup, training, and site visits", "Bulk local movement", 1800, "One-time", 1800, "Added", "Taxis, vehicle hire, loading/unloading, and local partner coordination travel."),
    BudgetRow("Additional logistics and training - Direct cost", "Trainer accommodation", "4 trainers x 7 nights", 50, "One-time", 1400, "Added", "Accommodation for trainers during setup, training, and go-live support."),
    BudgetRow("Additional logistics and training - Direct cost", "Trainer per diem", "4 trainers x 7 days", 24, "One-time", 672, "Added", "Meals and incidentals for trainers during onsite training week."),
    BudgetRow("Additional logistics and training - Direct cost", "Trainer roundtrip travel", "4 trainers x 2 legs", 72, "One-time", 576, "Added", "Transport for trainers for onsite delivery."),
    BudgetRow("Additional logistics and training - Direct cost", "Trainee starter kits", "27 trainees x USD 25", 25, "One-time", 675, "Added", "Notebook, pen, badge, printed quick guides, and basic training supplies."),
    BudgetRow("Additional logistics and training - Direct cost", "Training data bundles for practical sessions", "27 trainees x USD 8", 8, "One-time", 216, "Added", "Hands-on tablet/app testing and backup connectivity during training."),
    BudgetRow("Additional logistics and training - Direct cost", "Certificates and attendance administration", "27 trainees x USD 5", 5, "One-time", 135, "Added", "Completion certificates, attendance forms, and filing pack."),
    BudgetRow("Additional logistics and training - Direct cost", "Training venue internet/AV backup", "1 setup", 350, "One-time", 350, "Added", "Backup internet, adapters, sound, and AV support for training delivery."),
    BudgetRow("Additional logistics and training - Direct cost", "Google Meet system-integration workshop", "1 partner workshop", 800, "One-time", 800, "Added", "Preparation, meeting facilitation, minutes, integration actions, and follow-up configuration."),
    BudgetRow("Additional logistics and training - Direct cost", "Integration test SMS/call/USSD usage pool", "1 pool", 600, "One-time", 600, "Added", "Testing of fallback dispatch, driver replies, and telecom workflows before go-live."),
    BudgetRow("Additional logistics and training - Direct cost", "Equipment insurance, registration, and security deposit buffer", "1 buffer", 1500, "One-time", 1500, "Added", "Covers facility/equipment deposits, basic insurance, and registration costs if required."),
]


technical_services_v2 = [
    BudgetRow("Technical services from V2", "Requirement validation and system configuration", "1 work package", None, "One-time", 22000, "V2", "Dispatch workflow alignment, customization, setup, and testing."),
    BudgetRow("Technical services from V2", "Dispatch center platform enhancement", "1 work package", None, "One-time", 35000, "V2", "Existing platform customization, backend improvements, access control, and workflow refinement."),
    BudgetRow("Technical services from V2", "Dispatch engine optimization", "1 work package", None, "One-time", 40000, "V2", "Triage refinement, matching logic enhancement, escalation support, and referral workflow improvement."),
    BudgetRow("Technical services from V2", "Regional deployment support", "1 work package", None, "One-time", 40000, "V2", "Afar and Somali setup support, implementation guidance, and operational readiness."),
    BudgetRow("Technical services from V2", "Monitoring dashboard and reporting", "1 work package", None, "One-time", 40000, "V2", "KPI dashboards, reporting tools, MoH indicator alignment, and analytics."),
    BudgetRow("Technical services from V2", "Pilot implementation support", "9-month support package", None, "9", 50000, "V2", "Remote supervision, issue resolution, and optimization support."),
    BudgetRow("Technical services from V2", "Training and SOP development", "1 work package", None, "One-time", 40000, "V2", "Dispatcher training, workflow manuals, SOPs, and operational guidance; direct training venue/per diem remains separate."),
    BudgetRow("Technical services from V2", "Documentation and government handover", "1 work package", None, "One-time", 12000, "V2", "Technical documentation, sustainability framework, and final handover."),
    BudgetRow("Technical services from V2", "Technical support, maintenance, and warranty", "1 warranty/support package", None, "Post-deployment", 70000, "V2", "Stabilization, bug fixes, upgrades, and maintenance services."),
    BudgetRow("Technical services from V2", "Project management, coordination, administration, field supervision, and stakeholder coordination", "1 package", None, "9", 97000, "V2", "Governance, administration, reporting, staff salaries, field allowances, transportation, and stakeholder coordination."),
    BudgetRow("Technical services from V2", "Contingency and risk management", "1 allowance", None, "One-time", 20500, "V2", "Operational flexibility and implementation risk coverage already included in V2 total."),
]


all_rows = (
    base_capex
    + call_center_additions
    + base_opex
    + cloud_and_software
    + travel_lodging
    + training_ops
    + additional_logistics_training
    + technical_services_v2
)


section_order = [
    "Original V1 - CapEx",
    "Additional call center setup - CapEx",
    "Original V1 - OpEx",
    "Cloud hosting and subscriptions - OpEx",
    "Original V1 - Travel, lodging, and per diem",
    "Original V1 - Training operations",
    "Additional logistics and training - Direct cost",
    "Technical services from V2",
]


review_comments = [
    [
        "Include V2 service budget",
        "The second PDF should be included as a separate technical services and integration section, not hidden inside equipment costs.",
        "Added as 'Technical services from V2' in the consolidated budget.",
    ],
    [
        "Clarify procurement responsibility",
        "The partner says they will avail the listed items, but the bid still needs a complete costed bill of quantities.",
        "Workbook keeps cost for every item and marks source as V1, V2, or Added.",
    ],
    [
        "Correct arithmetic/formatting issues",
        "The V1 power-bank row appears malformed and the stated CapEx subtotal does not match the visible line items when corrected.",
        "Power banks treated as 20 x USD 36 = USD 720. The corrected calculated V1 direct subtotal is used.",
    ],
    [
        "Fix draft typo",
        "The V1 row 'Taining participants' per diem allowance' should be corrected before client sharing.",
        "Corrected to 'Training participants' per diem allowance'.",
    ],
    [
        "Reconcile contingency and multiplier note",
        "V1 mentions a baseline cost of USD 297,864 in the multiplier note, but the visible V1 total is USD 271,123 and recalculates differently after correcting the power-bank row.",
        "Added a review note; confirm before issuing a formal quote.",
    ],
    [
        "Avoid double counting",
        "V2 item 10 includes field allowances and transportation, while V1 separately budgets travel, lodging, per diem, vehicle, fuel, and maintenance.",
        "Keep V2 as professional/service fees and V1 as reimbursable direct costs, or revise item 10 wording if the partner challenges overlap.",
    ],
    [
        "Make logistics/accommodation explicit",
        "The partner specifically requested logistics and accommodation based on frequency.",
        "Kept V1 continuous onsite deployment and added trainer accommodation, trainer travel, local transport, equipment freight, insurance/deposit, and integration workshop logistics.",
    ],
    [
        "Add missing dispatch center items",
        "The draft listed some items in comments but did not price them.",
        "Added dual monitors, headsets, VoIP/SIP devices, wall display, firewall, PoE switch, APs, cabling, NAS, CCTV/access control, safety kit, AC/electrical stabilization, tablet mounts, spare tablets, radios, projector, and stationery.",
    ],
    [
        "Add cloud and external subscriptions",
        "Cloud hosting was mentioned but not priced by subscription type and quantity.",
        "Added production servers, worker, managed database, cache/queue, load balancer, object storage, staging, support plan, domain/DNS, workspace accounts, endpoint security, MDM, remote support, monitoring, PBX/IVR, toll-free/short code, SMS, USSD, maps, AI, email, helpdesk, call-recording storage, and driver airtime.",
    ],
    [
        "Offline-first scope",
        "Offline-first requires more than app caching; it needs telecom fallbacks and retry queues.",
        "Workbook includes SMS fallback, USSD flows, driver SMS replies, radio fallback, queue workers, object/log storage, and monitoring.",
    ],
    [
        "AI decision support",
        "Automatic dispatch from voice/text/USSD and AI decision support require transcription, triage rules, auditability, and human override.",
        "Added AI usage pool and an offline-first/AI sheet with implementation notes and required controls.",
    ],
    [
        "Taxes and telecom pricing",
        "Local VAT/withholding, telecom short-code approval fees, and exact SMS/call tariffs can change materially.",
        "Marked as assumptions; obtain vendor quotes before final contractual submission.",
    ],
]


offline_scope = [
    [
        "Driver app offline cache",
        "Mobile app local storage, conflict-safe sync, retry queue, background sync",
        "App can receive/retain assignment details and upload status when connectivity returns.",
        "Covered by technical services; validate scope with engineering.",
        "High",
    ],
    [
        "SMS dispatch fallback",
        "SMS gateway, message templates, delivery receipts, retry logic, audit log",
        "Dispatch sends incident ID, pickup point, destination, and action code by SMS when app push/data fails.",
        "SMS gateway fallback usage and setup lines.",
        "High",
    ],
    [
        "Driver SMS replies",
        "Inbound SMS webhook, short commands such as ACCEPT, ARRIVED, DEPARTED, COMPLETE",
        "Drivers can update trip status from any phone; system reconciles SMS with case record.",
        "SMS gateway and worker/queue server lines.",
        "High",
    ],
    [
        "USSD incident/status workflow",
        "USSD short code, menu tree, aggregator API, authentication rules",
        "Basic phones can submit incident requests or query case status without mobile data.",
        "USSD setup and monthly package lines.",
        "Medium",
    ],
    [
        "Automatic dispatch from voice",
        "PBX/IVR, call recording, speech-to-text, dispatcher confirmation screen",
        "Incoming voice calls can be transcribed and converted into structured incident draft fields.",
        "PBX/IVR, call recording, AI usage, and technical services lines.",
        "Medium",
    ],
    [
        "Automatic dispatch from text/USSD",
        "NLP classifier, triage rules, location extraction, validation queue",
        "Text/USSD requests can generate recommended dispatch actions with human approval.",
        "AI usage, USSD/SMS, maps/geocoding, dispatch engine optimization.",
        "Medium",
    ],
    [
        "AI decision support",
        "Rules engine, model-assisted triage, ETA/routing, escalation policy, audit trail",
        "System recommends priority, nearest vehicle, referral facility, and escalation while dispatcher remains accountable.",
        "AI usage, maps API, dispatch engine optimization, monitoring dashboard.",
        "Medium",
    ],
    [
        "Radio fallback",
        "Portable radios, dispatch base charger, SOP for radio-coded updates",
        "Operational communication if internet/mobile network fails locally.",
        "Portable radio and base set lines.",
        "Medium",
    ],
    [
        "Monitoring and accountability",
        "Grafana/Uptime Robot/Sentry, call logs, SMS receipts, USSD logs, user audit logs",
        "Shows failures quickly and provides evidence for SLA, quality, and warranty issues.",
        "Monitoring, storage, and technical support lines.",
        "High",
    ],
]


assumptions = [
    ["Pilot duration", "9 months", "Used for rent, connectivity, data, cloud, software, and support subscriptions."],
    ["Dispatch center count", "1 center", "Matches partner email and V1 baseline."],
    ["Trainees", "7 dispatch team and up to 20 drivers", "Budget uses 27 trainees for training venue/catering/per diem/materials."],
    ["Driver/tablet count", "20 active tablets plus 2 spares", "Covers the requested 15-20 drivers and provides resilience."],
    ["Core field team", "5 people", "Retained from V1 continuous onsite travel/lodging assumption."],
    ["Cloud model", "Cloud hosted, not on-premises", "Uses production, worker, managed database, cache, storage, staging, support, and monitoring subscriptions."],
    ["Telecom usage", "10,000 SMS/month and one USSD package", "Usage-based costs must be refreshed after telecom quotations and expected case volume are confirmed."],
    ["Taxes/duties", "Not included unless hidden in supplier prices", "Add VAT, withholding, import duties, and local taxes if applicable to the bid format."],
    ["Double-count risk", "Needs management review", "V2 item 10 mentions field allowances/transportation while V1 has direct travel/logistics lines."],
    ["Client-facing decision", "Conservative comprehensive total", "For negotiation, show direct reimbursables and technical-service fees separately."],
]


def subtotal(rows: Iterable[BudgetRow]) -> float:
    return sum(row.total for row in rows)


def style_sheet(ws, freeze: str = "A2") -> None:
    ws.freeze_panes = freeze
    ws.sheet_view.showGridLines = False
    thin = Side(style="thin", color="D9E2F3")
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(top=thin, left=thin, right=thin, bottom=thin)
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.auto_filter.ref = ws.dimensions


def autosize(ws, widths: dict[int, int] | None = None) -> None:
    widths = widths or {}
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        if col_idx in widths:
            ws.column_dimensions[col_letter].width = widths[col_idx]
            continue
        max_len = 0
        for cell in ws[col_letter]:
            text = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, min(len(text), 60))
        ws.column_dimensions[col_letter].width = max(12, max_len + 2)


def write_budget_sheet(ws, rows: Sequence[BudgetRow], include_global_summary: bool = False) -> None:
    headers = [
        "Category",
        "Item Description",
        "Qty / Calculation",
        "Unit / Rate (USD)",
        "Period / Months",
        "Total Cost (USD)",
        "Source",
        "Justification / Notes",
    ]
    ws.append(headers)
    for category in section_order:
        section_rows = [row for row in rows if row.category == category]
        if not section_rows:
            continue
        for row in section_rows:
            ws.append([row.category, row.item, row.qty_calc, row.unit_rate, row.months, row.total, row.source, row.notes])
        ws.append([category, "Subtotal", "", "", "", subtotal(section_rows), "", ""])
        subtotal_row = ws.max_row
        for cell in ws[subtotal_row]:
            cell.fill = PatternFill("solid", fgColor="D9EAF7")
            cell.font = Font(bold=True)

    if include_global_summary:
        v1_direct = subtotal(base_capex + base_opex + travel_lodging + training_ops)
        v1_contingency = round(v1_direct * 0.20)
        added_direct = subtotal(call_center_additions + cloud_and_software + additional_logistics_training)
        added_contingency = round(added_direct * 0.20)
        v2_total = subtotal(technical_services_v2)
        grand_total = v1_direct + v1_contingency + added_direct + added_contingency + v2_total

        summary_rows = [
            ["SUMMARY", "Corrected V1 direct subtotal", "", "", "", v1_direct, "Calculated", "Visible V1 rows recalculated after correcting power-bank row."],
            ["SUMMARY", "Corrected V1 contingency at 20%", "", "", "", v1_contingency, "Calculated", "Applied to corrected V1 direct subtotal."],
            ["SUMMARY", "Additional omitted direct-cost subtotal", "", "", "", added_direct, "Calculated", "New call-center, cloud/software, logistics, and training additions."],
            ["SUMMARY", "Additional contingency at 20%", "", "", "", added_contingency, "Calculated", "Recommended buffer for newly added direct costs."],
            ["SUMMARY", "V2 technical-service total", "", "", "", v2_total, "V2", "Includes V2 contingency/risk management line."],
            ["SUMMARY", "COMPREHENSIVE CONSERVATIVE TOTAL", "", "", "", grand_total, "Calculated", "Use as a review figure until taxes, telecom quotes, and double-count checks are resolved."],
        ]
        ws.append([])
        for row in summary_rows:
            ws.append(row)
            current = ws.max_row
            fill = "FFF2CC" if "TOTAL" not in str(row[1]) else "C6E0B4"
            for cell in ws[current]:
                cell.fill = PatternFill("solid", fgColor=fill)
                cell.font = Font(bold=True)

    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=4).number_format = '$#,##0.00'
        ws.cell(row=row, column=6).number_format = '$#,##0.00'
    style_sheet(ws)
    autosize(ws, {1: 34, 2: 42, 3: 28, 4: 16, 5: 16, 6: 18, 7: 16, 8: 72})


def write_simple_table(ws, headers: Sequence[str], rows: Sequence[Sequence[object]], widths: dict[int, int] | None = None) -> None:
    ws.append(list(headers))
    for row in rows:
        ws.append(list(row))
    style_sheet(ws)
    autosize(ws, widths)


def create_workbook() -> None:
    wb = Workbook()
    wb.remove(wb.active)

    ws = wb.create_sheet("00 Review Notes")
    write_simple_table(
        ws,
        ["Review Area", "Comment", "Workbook Treatment"],
        review_comments,
        {1: 30, 2: 72, 3: 72},
    )

    ws = wb.create_sheet("01 Consolidated Budget")
    write_budget_sheet(ws, all_rows, include_global_summary=True)

    ws = wb.create_sheet("02 Call Center Items")
    write_budget_sheet(ws, base_capex + call_center_additions)

    ws = wb.create_sheet("03 Cloud Subscriptions")
    write_budget_sheet(ws, cloud_and_software)

    ws = wb.create_sheet("04 Technical Services V2")
    write_budget_sheet(ws, technical_services_v2)

    ws = wb.create_sheet("05 Training Logistics")
    write_budget_sheet(ws, travel_lodging + training_ops + additional_logistics_training)

    ws = wb.create_sheet("06 Offline AI Scope")
    write_simple_table(
        ws,
        ["Capability", "Required Components", "How It Works", "Budget Coverage", "Priority"],
        offline_scope,
        {1: 30, 2: 48, 3: 68, 4: 52, 5: 12},
    )

    ws = wb.create_sheet("07 Assumptions Risks")
    write_simple_table(
        ws,
        ["Topic", "Assumption / Risk", "Budget Implication"],
        assumptions,
        {1: 26, 2: 46, 3: 74},
    )

    cover = wb.create_sheet("README", 0)
    cover.append(["HEARTS Provisional Regional Hub Pilot Budget Review"])
    cover.append(["Prepared output", str(OUTPUT_PATH.name)])
    cover.append(["Source 1", "HEARTS_Provisional_Regional_Hub_Pilot_Budget_Baseline_V1_7770.pdf"])
    cover.append(["Source 2", "HEARTS_Provisional_Regional_Hub_Pilot_Budget_Baseline_V2_4a03.pdf"])
    cover.append(["Purpose", "Review boss draft, include second sheet, add missed call-center/cloud/software/logistics/accommodation/training/offline-first/AI cost items, and generate an Excel file suitable for Google Sheets upload."])
    cover.append(["Important note", "Totals are planning estimates. Confirm taxes, exact telecom tariffs, cloud vendor rates, center city, and whether V2 field allowances overlap V1 direct travel/logistics before contractual submission."])
    cover.append(["Recommended sharing approach", "Share the consolidated budget plus the review notes; keep technical services and direct reimbursable costs visibly separate for negotiation."])
    cover.merge_cells("A1:B1")
    cover["A1"].font = Font(size=16, bold=True, color="1F4E78")
    cover["A1"].fill = PatternFill("solid", fgColor="D9EAF7")
    for row in cover.iter_rows(min_row=2):
        row[0].font = Font(bold=True)
    style_sheet(cover, freeze="A2")
    autosize(cover, {1: 28, 2: 110})

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_PATH)


if __name__ == "__main__":
    create_workbook()
    print(f"Wrote {OUTPUT_PATH}")
