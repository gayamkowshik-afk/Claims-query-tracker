"""
generate_data.py
Creates the SIMULATED data used in this project (nothing here is real customer data).

Outputs (in ./data):
    sla_targets.csv      - SLA hours per query category
    knowledge_base.csv   - diagnosis questions + resolution steps per issue
    case_log.csv         - ~450 support cases (calls and emails)
    callbacks.csv        - scheduled follow-up calls for cases that needed one

Run:  python generate_data.py
"""
import csv
import random
from datetime import datetime, timedelta, date, time
from math import log

random.seed(2026)

AS_OF = date(2026, 11, 27)          # "today" for the simulation
START = date(2026, 9, 1)
N_CASES = 450

# ---------------------------------------------------------------------------
# 1. Query categories and SLA targets
#    (name, applies_to, SLA hours, relative volume weight)
# ---------------------------------------------------------------------------
CATEGORIES = [
    ("Claim Intimation Guidance",     "Both",   4,  5),
    ("Claim Status Enquiry",          "Both",   4, 17),
    ("Cashless Pre-Auth Query",       "Health", 4,  6),
    ("Document Upload Issue",         "Both",   8,  7),
    ("Policy Coverage Query",         "Both",   8,  5),
    ("Garage / Cashless Repair Query","Motor",  8,  5),
    ("Missing Documents",             "Both",  24, 22),
    ("Re-submission Guidance",        "Both",  24,  5),
    ("Bank Detail Update",            "Both",  24,  3),
    ("Deduction Explanation",         "Health",24,  4),
    ("Claim Rejected Query",          "Both",  48,  8),
    ("Reimbursement Delay",           "Both",  48,  9),
    ("Surveyor Delay",                "Motor", 48,  3),
    ("Partial Settlement Dispute",    "Both",  72,  3),
]

# chance that an "alternative option" was offered, and what the options are
ALT_OPTIONS = {
    "Claim Rejected Query": (0.75, ["Reconsideration request raised",
                                    "Re-submission with corrected documents",
                                    "Escalated to senior claims reviewer"]),
    "Partial Settlement Dispute": (0.90, ["Partial amount released as interim payment",
                                          "Re-assessment requested with itemised bills"]),
    "Reimbursement Delay": (0.40, ["Priority follow-up raised with payments team",
                                   "Bank details re-verified and payment re-initiated"]),
    "Deduction Explanation": (0.45, ["Itemised deduction breakup shared",
                                     "Reconsideration requested for non-medical items"]),
    "Cashless Pre-Auth Query": (0.30, ["Converted to reimbursement claim"]),
    "Missing Documents": (0.35, ["Alternate document accepted (e.g. discharge summary copy)",
                                 "Extended document submission window"]),
    "Garage / Cashless Repair Query": (0.50, ["Alternate network garage suggested"]),
    "Surveyor Delay": (0.60, ["Alternate surveyor slot offered"]),
    "Re-submission Guidance": (0.25, ["Pre-submission checklist shared by email"]),
}

# ---------------------------------------------------------------------------
# 2. Agents. Vikram is a new joiner (starts in October, slower at first).
# ---------------------------------------------------------------------------
AGENTS = {
    "Riya Sharma":   dict(speed=0.90, weight=14, joined=date(2026, 1, 1)),
    "Amit Verma":    dict(speed=0.95, weight=13, joined=date(2026, 1, 1)),
    "Neha Singh":    dict(speed=0.85, weight=14, joined=date(2026, 1, 1)),
    "Karan Patel":   dict(speed=1.00, weight=12, joined=date(2026, 1, 1)),
    "Pooja Nair":    dict(speed=0.92, weight=13, joined=date(2026, 1, 1)),
    "Rahul Mehta":   dict(speed=1.05, weight=12, joined=date(2026, 1, 1)),
    "Sneha Iyer":    dict(speed=0.88, weight=12, joined=date(2026, 1, 1)),
    "Vikram Joshi":  dict(speed=1.30, weight=10, joined=date(2026, 10, 5)),
}

# ---------------------------------------------------------------------------
# 3. Knowledge base (diagnosis flow + resolution steps)
# ---------------------------------------------------------------------------
KB = [
    ("KB-01", "Claim Intimation Guidance", "Both",
     "How do I raise a claim? / I met with an accident, what now?",
     "1. Is this a health or motor claim?\n2. Is the policy active (check policy number and expiry)?\n3. Is it a planned hospitalisation, emergency, accident or theft?\n4. Has the loss already been reported to the insurer?",
     "1. Confirm policy is active and the loss falls in the policy period.\n2. Give the intimation route: toll-free number, app or email.\n3. Note date of loss, hospital or garage name and contact number.\n4. Generate the claim reference and share it by SMS or email.\n5. List the documents needed for this claim type.",
     "Share the pre-submission checklist for the claim type", "Policy is lapsed or loss date is outside the policy period"),
    ("KB-02", "Claim Status Enquiry", "Both",
     "What is the status of my claim?",
     "1. Can you share the claim number or policy number?\n2. Verify caller identity (DOB, registered mobile).\n3. When was the claim registered?",
     "1. Search the claim in the system and read the current stage.\n2. Explain the stage in plain words (registered, under review, query raised, approved, paid).\n3. Tell the customer the next step and the expected date.\n4. If a query is pending on the customer side, tell them exactly what is needed.\n5. Offer SMS or email status updates.",
     "Offer proactive status updates by SMS", "Claim is stuck at one stage beyond its normal turnaround"),
    ("KB-03", "Cashless Pre-Auth Query", "Health",
     "Hospital says pre-authorisation is pending or rejected.",
     "1. Which hospital, and is it in the network?\n2. When was the pre-auth request sent?\n3. Is the treatment planned or an emergency?\n4. Did the hospital receive any query or rejection letter?",
     "1. Check pre-auth status and the reason code in the system.\n2. If medical information is missing, ask the hospital to resend the form.\n3. If the hospital is out of network, explain reimbursement route.\n4. Follow up with the cashless desk and give the customer a time estimate.\n5. Call back once the decision is updated.",
     "Convert to reimbursement claim if cashless is not possible", "Emergency admission and pre-auth is pending for more than 4 hours"),
    ("KB-04", "Document Upload Issue", "Both",
     "The app or portal will not let me upload my documents.",
     "1. Which device and browser or app version?\n2. What error message is shown?\n3. File size and format (PDF/JPG)?\n4. Does it fail for every file or just one?",
     "1. Ask the customer to keep each file under the size limit, in PDF or JPG.\n2. Try a different browser or update the app.\n3. If it still fails, accept documents by email and attach them to the claim manually.\n4. Confirm receipt to the customer in writing.\n5. Log the issue for the tech team if it repeats.",
     "Accept documents by email as a one-time exception", "Same upload error reported by 3 or more customers in a day"),
    ("KB-05", "Policy Coverage Query", "Both",
     "Is this treatment or damage covered?",
     "1. Policy number and plan type?\n2. What treatment, procedure or damage is it?\n3. Any waiting period or pre-existing condition involved?\n4. Is there a sub-limit, co-pay or add-on on the policy?",
     "1. Open the policy schedule and check inclusions and exclusions.\n2. Check waiting period, sub-limits and add-ons (for motor: zero depreciation, engine protect).\n3. Explain coverage in plain words, not clause numbers.\n4. State clearly that the final decision is taken at claim assessment.\n5. Send the relevant policy wording page by email.",
     "Suggest a suitable add-on or top-up at renewal", "Customer disputes the policy wording or exclusion"),
    ("KB-06", "Garage / Cashless Repair Query", "Motor",
     "Garage is asking me to pay / not accepting cashless.",
     "1. Garage name and city?\n2. Is it a network garage?\n3. Has the vehicle been inspected or approved by the surveyor?\n4. What amount is the garage asking for?",
     "1. Check if the garage is in the cashless network.\n2. Confirm the approved estimate and the customer's deductible or depreciation share.\n3. Explain that only the deductible and non-covered parts are payable by the customer.\n4. Call the garage workshop manager to confirm the approval.\n5. If not a network garage, explain the reimbursement route.",
     "Suggest the nearest alternate network garage", "Garage refuses cashless despite an approved estimate"),
    ("KB-07", "Missing Documents", "Both",
     "You asked for documents, but I already sent them. / What documents are needed?",
     "1. Which claim number?\n2. Which documents did you send, and how (email, app, courier)?\n3. When did you send them?\n4. Have you got the query letter that lists what is missing?",
     "1. Open the claim and read the pending document list.\n2. Check whether the documents were received but not indexed.\n3. If received, ask the back-office team to re-index and update the claim.\n4. If not received, read out the exact list (discharge summary, final bill, investigation reports for health; RC, DL, FIR, photos for motor).\n5. Give a clear last date and a callback time.",
     "Accept an alternate document or give a short extension", "Customer has already sent documents twice and they still show as missing"),
    ("KB-08", "Re-submission Guidance", "Both",
     "My claim was returned. How do I send it again?",
     "1. What reason was given for return?\n2. Which document needs correction?\n3. Is the claim still inside the filing time limit?",
     "1. Read the return reason from the claim notes.\n2. Explain what exactly has to be corrected (signature, bill number, date mismatch, legibility).\n3. Share the re-submission checklist.\n4. Confirm the channel and the last date.\n5. Schedule a callback to confirm receipt.",
     "Share the pre-submission checklist and a sample filled form", "Filing time limit has already passed"),
    ("KB-09", "Bank Detail Update", "Both",
     "My payment failed / I want to change my bank account.",
     "1. Was the payment marked as failed or returned?\n2. Which account number should receive the payment?\n3. Can you share a cancelled cheque or a bank statement page?",
     "1. Check the payment status and the return reason.\n2. Explain that account holder name must match the policyholder.\n3. Collect cancelled cheque copy and update the bank details after verification.\n4. Request re-initiation of the payment.\n5. Give the expected credit date.",
     "Re-verify bank details and re-initiate payment", "Payment has failed twice for the same claim"),
    ("KB-10", "Deduction Explanation", "Health",
     "Why was less money paid than my hospital bill?",
     "1. Claim number and the amount received?\n2. Do you have the settlement letter?\n3. Which items are you asking about?",
     "1. Open the settlement breakup in the system.\n2. Explain each deduction in simple words: non-medical items, co-pay, room rent limit, sub-limit, policy exclusions.\n3. Show which deductions follow the policy terms.\n4. If an item looks wrongly deducted, raise a reconsideration request.\n5. Email an itemised breakup to the customer.",
     "Raise reconsideration for items that look wrongly deducted", "Deduction is above 30% of the claimed amount"),
    ("KB-11", "Claim Rejected Query", "Both",
     "Why was my claim rejected?",
     "1. Claim number and the rejection letter date?\n2. What reason is written in the letter?\n3. Was the information given at the time of purchase complete?\n4. Do you have any extra documents that support the claim?",
     "1. Read the rejection reason from the claim file.\n2. Explain the reason in plain words and point to the policy clause.\n3. Check whether it is a documentation gap (fixable) or a policy exclusion (not fixable).\n4. If fixable, guide the customer on re-submission with corrected documents.\n5. If a dispute remains, raise a reconsideration request and explain the grievance route.",
     "Reconsideration request or re-submission with corrected documents", "Customer asks for a formal grievance or mentions the ombudsman"),
    ("KB-12", "Reimbursement Delay", "Both",
     "I submitted everything weeks ago, where is my money?",
     "1. Claim number and date all documents were submitted?\n2. Has the claim been approved?\n3. Was a payment date or UTR shared with you?",
     "1. Check the stage: approved but unpaid, or still under review.\n2. If approved, check the payment queue and the bank details.\n3. If under review, check for a pending internal query.\n4. Raise a priority follow-up with the payments or claims team.\n5. Give a realistic date and call back on that date.",
     "Priority follow-up with the payments team", "Claim is approved but unpaid for more than 7 days"),
    ("KB-13", "Surveyor Delay", "Motor",
     "No surveyor has come to inspect my vehicle.",
     "1. Claim number and vehicle location?\n2. When was the surveyor assigned?\n3. Has the surveyor contacted you?",
     "1. Check if a surveyor is assigned and the assignment date.\n2. Contact the surveyor or the surveyor desk for an inspection slot.\n3. If none is assigned, request assignment as urgent.\n4. Tell the customer the slot and send it by SMS.\n5. Advise the customer not to start repairs until inspection, unless advised otherwise.",
     "Offer another surveyor slot or a photo-based assessment", "No inspection has happened 3 days after intimation"),
    ("KB-14", "Partial Settlement Dispute", "Both",
     "You paid only part of my claim and I do not agree.",
     "1. Claim number and amount paid against amount claimed?\n2. Which part of the claim do you disagree with?\n3. Do you have supporting bills or estimates for the unpaid part?",
     "1. Open the assessment sheet and the breakup of approved and disallowed amounts.\n2. Explain the basis of each disallowed amount.\n3. Confirm that the paid amount is without prejudice to the balance.\n4. If new documents support the balance, accept them for re-assessment.\n5. Raise a re-assessment request and share the expected turnaround.",
     "Interim payment now, re-assessment for the balance", "Customer rejects the settlement formally"),
]

# ---------------------------------------------------------------------------
# helper functions
# ---------------------------------------------------------------------------
def weighted_choice(items, weights):
    return random.choices(items, weights=weights, k=1)[0]


def pick_date():
    """Pick a working date between START and AS_OF (no Sundays, quieter Saturdays)."""
    days = []
    weights = []
    d = START
    day_w = {0: 1.30, 1: 1.10, 2: 1.00, 3: 1.00, 4: 0.95, 5: 0.50, 6: 0.0}
    while d <= AS_OF:
        days.append(d)
        weights.append(day_w[d.weekday()])
        d += timedelta(days=1)
    return weighted_choice(days, weights)


def pick_time():
    hour = weighted_choice(list(range(9, 20)), [6, 10, 11, 8, 6, 7, 9, 8, 6, 4, 2])
    return time(hour, random.randint(0, 59))


def pick_agent(d):
    names = [n for n, a in AGENTS.items() if d >= a["joined"]]
    return weighted_choice(names, [AGENTS[n]["weight"] for n in names])


def pick_priority(cat):
    if cat in ("Claim Rejected Query", "Partial Settlement Dispute", "Reimbursement Delay"):
        return weighted_choice(["High", "Medium", "Low"], [55, 35, 10])
    if cat == "Cashless Pre-Auth Query":
        return weighted_choice(["High", "Medium", "Low"], [65, 30, 5])
    if cat in ("Claim Status Enquiry", "Policy Coverage Query", "Bank Detail Update"):
        return weighted_choice(["High", "Medium", "Low"], [8, 42, 50])
    return weighted_choice(["High", "Medium", "Low"], [20, 50, 30])


def resolution_hours(cat, sla, channel, agent, d):
    """Resolution time in calendar hours. Slightly slower on email, on
    dependency-heavy categories, and for the new joiner in his first weeks."""
    ratio = random.lognormvariate(log(0.45), 0.50)
    factor = AGENTS[agent]["speed"]
    if agent == "Vikram Joshi":
        factor *= 1.0 if d >= date(2026, 11, 2) else 1.20     # learning curve
    if channel == "Email":
        factor *= 1.35
    if cat in ("Missing Documents", "Reimbursement Delay", "Surveyor Delay"):
        factor *= 1.20
    hrs = sla * ratio * factor
    return round(max(0.3, hrs), 1)


def csat_score(met_sla, cat):
    if met_sla:
        weights = [2, 4, 14, 38, 42]
    else:
        weights = [12, 22, 30, 24, 12]
    score = weighted_choice([1, 2, 3, 4, 5], weights)
    if cat in ("Claim Rejected Query", "Partial Settlement Dispute", "Deduction Explanation") and random.random() < 0.30:
        score = max(1, score - 1)
    return score


# ---------------------------------------------------------------------------
# build case log
# ---------------------------------------------------------------------------
sla_lookup = {c[0]: c[2] for c in CATEGORIES}
DOC_CATS = ("Missing Documents", "Re-submission Guidance", "Document Upload Issue")
DISPUTE_CATS = ("Claim Rejected Query", "Partial Settlement Dispute", "Reimbursement Delay",
                "Deduction Explanation", "Surveyor Delay")

raw = []
for _ in range(N_CASES):
    d = pick_date()
    t = pick_time()
    claim_type = weighted_choice(["Health", "Motor"], [60, 40])
    pool = [c for c in CATEGORIES if c[1] in ("Both", claim_type)]
    cat = weighted_choice([c[0] for c in pool], [c[3] for c in pool])
    channel = weighted_choice(["Call", "Email"], [55, 45])
    raw.append((datetime.combine(d, t), channel, claim_type, cat))

raw.sort(key=lambda r: r[0])
as_of_end = datetime.combine(AS_OF, time(23, 59))

cases = []
for i, (dt, channel, claim_type, cat) in enumerate(raw, start=1):
    d = dt.date()
    agent = pick_agent(d)
    sla = sla_lookup[cat]
    priority = pick_priority(cat)
    age = (AS_OF - d).days

    hrs = resolution_hours(cat, sla, channel, agent, d)
    finish = dt + timedelta(hours=hrs)

    # decide status
    p_open = 0.02 if age > 10 else (0.07 if age > 3 else 0.12)
    if finish > as_of_end:
        status, hrs_out = "In Progress", ""
    elif random.random() < p_open:
        hrs_out = ""
        if cat in DOC_CATS:
            status = "Pending Customer Docs"
        elif cat in DISPUTE_CATS:
            status = "Escalated"
        else:
            status = "In Progress"
    else:
        status, hrs_out = "Resolved", hrs
    if status != "Resolved":
        hrs_out = ""
        if status == "In Progress" and cat in DOC_CATS and random.random() < 0.5:
            status = "Pending Customer Docs"

    met = status == "Resolved" and hrs <= sla
    csat = ""
    if status == "Resolved" and random.random() < 0.72:
        csat = csat_score(met, cat)

    # alternative option
    alt = "None"
    if cat in ALT_OPTIONS and status in ("Resolved", "Escalated"):
        p, opts = ALT_OPTIONS[cat]
        if random.random() < p:
            alt = random.choice(opts)

    # call-back needed?
    if status != "Resolved":
        cb = "Y" if random.random() < 0.9 else "N"
    elif cat in DOC_CATS or cat in DISPUTE_CATS:
        cb = "Y" if random.random() < 0.45 else "N"
    else:
        cb = "Y" if random.random() < 0.08 else "N"

    cases.append(dict(
        ticket=f"CQT-2026-{i:04d}", date=d, time=dt.time(), channel=channel,
        claim_type=claim_type, category=cat, priority=priority, agent=agent,
        status=status, res_hrs=hrs_out, csat=csat, callback=cb, alt=alt,
    ))

# ---------------------------------------------------------------------------
# build call-back tracker
# ---------------------------------------------------------------------------
FEEDBACK = {
    "Resolved on call": ["Happy with the explanation", "Thanks, got the payment update",
                         "Clear steps, will upload today", "Issue sorted, no further help needed",
                         "Satisfied with the follow-up"],
    "Customer not reachable": ["Phone switched off, will retry", "No answer on two attempts",
                               "Asked to call after 6 pm"],
    "Rescheduled": ["Customer travelling, asked for a later call", "Busy at hospital, call tomorrow",
                    "Wants to call back after collecting documents"],
    "Needs escalation": ["Not satisfied with the reason, wants senior review",
                         "Disputes the deduction, sent to claims reviewer",
                         "Asked for a formal complaint"],
    "Awaiting documents": ["Will send the bill by tomorrow", "Documents with the hospital, needs 2 days",
                           "Waiting for FIR copy"],
}
OUTCOME_W = [("Resolved on call", 55), ("Customer not reachable", 12), ("Rescheduled", 13),
             ("Needs escalation", 10), ("Awaiting documents", 10)]

callbacks = []
for c in cases:
    if c["callback"] != "Y":
        continue
    due = c["date"] + timedelta(days=random.randint(1, 3))
    if due.weekday() == 6:                      # no Sunday call-backs
        due += timedelta(days=1)
    unresolved = c["status"] != "Resolved"
    if not unresolved and due < AS_OF and random.random() < 0.92:
        status = "Completed"
        done = min(due + timedelta(days=random.choice([0, 0, 0, 1])), AS_OF)
        outcome = weighted_choice([o for o, _ in OUTCOME_W], [w for _, w in OUTCOME_W])
        fb = random.choice(FEEDBACK[outcome]) if random.random() < 0.7 else ""
    else:
        status, done, outcome, fb = "Pending", "", "", ""
    callbacks.append(dict(ticket=c["ticket"], due=due, status=status, done=done,
                          outcome=outcome, feedback=fb))

# ---------------------------------------------------------------------------
# write CSVs
# ---------------------------------------------------------------------------
with open("data/sla_targets.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["Query Category", "Applies To", "SLA Target (hrs)"])
    for name, applies, sla, _ in CATEGORIES:
        w.writerow([name, applies, sla])

with open("data/knowledge_base.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["KB ID", "Query Category", "Applies To", "Typical Customer Words",
                "Diagnosis Questions", "Resolution Steps", "Alternative Option To Offer", "Escalate If"])
    for row in KB:
        w.writerow(row)

with open("data/case_log.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["Ticket ID", "Date", "Time", "Channel", "Claim Type", "Query Category", "Priority",
                "Assigned Agent", "Status", "Resolution Time (hrs)", "CSAT (1-5)",
                "Callback Required", "Alternative Option Offered"])
    for c in cases:
        w.writerow([c["ticket"], c["date"].isoformat(), c["time"].strftime("%H:%M"), c["channel"],
                    c["claim_type"], c["category"], c["priority"], c["agent"], c["status"],
                    c["res_hrs"], c["csat"], c["callback"], c["alt"]])

with open("data/callbacks.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["Ticket ID", "Callback Due Date", "Status", "Completed On", "Call Outcome", "Customer Feedback"])
    for c in callbacks:
        w.writerow([c["ticket"], c["due"].isoformat(), c["status"],
                    c["done"].isoformat() if c["done"] else "", c["outcome"], c["feedback"]])

print(f"cases: {len(cases)} | callbacks: {len(callbacks)} | KB entries: {len(KB)}")
