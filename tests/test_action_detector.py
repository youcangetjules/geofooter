#!/usr/bin/env python3
"""Reply-need detection: a question mark is not an action item.

Run: python tests/test_action_detector.py
"""
from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from guri.action_detector import (  # noqa: E402
    analyse_reply_need,
    classify_question,
    looks_like_bulk_mail,
    strip_quoted_history,
)

# (name, subject, body, sender, expect_reply)
CASES = [
    # --- should NOT be flagged -------------------------------------------- #
    (
        "marketing question subject",
        "Ready to cut your energy bill?",
        "Switch today and save up to 40%. Want to know more? Click below.\n"
        "Unsubscribe | Manage preferences",
        "offers@energydeals.com",
        False,
    ),
    (
        "did you know newsletter",
        "Did you know your data is being sold?",
        "Every day brokers trade your details. Interested in stopping it?\n"
        "You are receiving this email because you subscribed.\nUnsubscribe",
        "newsletter@privacynews.io",
        False,
    ),
    (
        "courtesy sign-off only",
        "Your invoice for September",
        "Hi Julia,\n\nPlease find attached the invoice for September.\n\n"
        "If you have any questions, please let me know.\n\nKind regards,\nSam",
        "accounts@supplier.co.uk",
        False,
    ),
    (
        "no-reply notification",
        "Your order has shipped",
        "Your parcel is on its way. Track it here. Do not reply to this message.",
        "no-reply@shop.example.com",
        False,
    ),
    (
        "automated alert with question",
        "Is your backup up to date?",
        "This is an automated notification from BackupBot. "
        "Your last backup ran 3 days ago. Unsubscribe from these alerts.",
        "notifications@backupbot.io",
        False,
    ),
    (
        "FYI with no ask",
        "FYI - minutes from Tuesday",
        "Hi all,\n\nMinutes attached for reference.\n\nThanks,\nPat",
        "pat@partner.com",
        False,
    ),
    (
        "old request in quoted history only",
        "RE: Contract",
        "Thanks, that all looks fine now.\n\n"
        "-----Original Message-----\n"
        "From: Sam <sam@partner.com>\n"
        "Could you please confirm the start date and send your signed copy?\n",
        "sam@partner.com",
        False,
    ),
    # --- should BE flagged ------------------------------------------------ #
    (
        "direct ask in body",
        "Contract start date",
        "Hi Julia,\n\nCould you confirm the start date before Friday?\n\nSam",
        "sam@partner.com",
        True,
    ),
    (
        "question aimed at recipient",
        "Tuesday",
        "Are you free at 3pm on Tuesday to go through the numbers?",
        "chris@client.com",
        True,
    ),
    (
        "please advise, no question mark",
        "Invoice discrepancy",
        "The totals do not match our records. Please advise how you want to proceed.",
        "finance@client.com",
        True,
    ),
    (
        "awaiting your feedback",
        "Draft proposal",
        "Draft attached. Awaiting your feedback before we send it on.",
        "alex@agency.com",
        True,
    ),
    (
        "real ask despite polite closing",
        "Signed forms",
        "Hi Julia,\n\nCan you send over the signed forms today?\n\n"
        "If you have any questions, do not hesitate to contact me.\n\nRegards,\nDee",
        "dee@legal.com",
        True,
    ),
    (
        "chase for update",
        "Any update on the migration?",
        "Just checking in - any update on the migration plan?",
        "ops@client.com",
        True,
    ),
]


def main() -> int:
    failures = []
    for name, subject, body, sender, expected in CASES:
        res = analyse_reply_need(subject, body, sender=sender, recipient_role="to")
        ok = res.needs_reply == expected
        flag = "PASS" if ok else "FAIL"
        print(
            f"[{flag}] {name}\n"
            f"        needs_reply={res.needs_reply} (expected {expected}) "
            f"confidence={res.confidence} bulk={res.bulk}\n"
            f"        {res.reasons[0] if res.reasons else ''}"
        )
        if not ok:
            failures.append(name)

    print("\n-- unit checks --")
    assert classify_question("Did you know we cut bills by 40%?") == "rhetorical"
    assert classify_question("Could you confirm the date?") == "direct"
    assert classify_question("If you have any questions?") == "courtesy"
    assert classify_question("Are you free Tuesday?") == "direct"
    assert classify_question("What time does it start?") == "open"
    assert looks_like_bulk_mail("no-reply@x.com", "", "")[0] is True
    assert looks_like_bulk_mail("sam@partner.com", "Hi", "Thanks")[0] is False
    assert "Could you" not in strip_quoted_history(
        "Thanks.\n-----Original Message-----\nCould you confirm?"
    )
    print("unit checks passed")

    print(f"\n{len(CASES) - len(failures)}/{len(CASES)} cases passed")
    if failures:
        print("failed: " + ", ".join(failures))
        return 1
    return 0


def test_reply_need_cases() -> None:
    assert main() == 0


if __name__ == "__main__":
    raise SystemExit(main())
