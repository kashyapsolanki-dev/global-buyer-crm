import sys
import unittest
import json
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "development"))

from crm_rules import (  # noqa: E402
    AcceptanceEvent,
    RuleViolation,
    current_acceptance,
    cumulative_charge_consumption,
    largest_remainder,
    net_booked,
    normalize_quantity,
    normalize_unit_price,
    pipeline_value,
    remaining_charge_share,
    remaining_pool_capacity,
    validate_cancellation,
    validate_order_confirmation,
    validate_pool_revision,
    validate_acceptance_event,
    follow_up_bucket,
    sample_is_sent,
)


class AcceptanceFixtureTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        fixture_path = ROOT / "testing" / "fixtures" / "v1_acceptance_cases.json"
        cls.fixture = json.loads(fixture_path.read_text())

    def test_fixture_cross_version_and_cancellation_cases(self):
        first = self.fixture["allocation_revisions"][0]
        remaining = remaining_pool_capacity(
            Decimal(first["accepted_capacity_base"]),
            Decimal(first["confirmed_base"]),
            Decimal(first["canceled_base"]),
        )
        self.assertEqual(remaining, Decimal(first["expected_remaining_base"]))

        cancellation = self.fixture["cancellation"]
        net = Decimal(cancellation["confirmed_quantity"]) - Decimal(cancellation["canceled_quantity"])
        self.assertEqual(net, Decimal(cancellation["net_allocated_quantity"]))
        remaining_after_cancel = remaining_pool_capacity(
            Decimal("100"),
            Decimal(cancellation["confirmed_quantity"]),
            Decimal(cancellation["canceled_quantity"]),
        )
        self.assertEqual(remaining_after_cancel, Decimal("70"))

    def test_fixture_charge_cases(self):
        tie_case = self.fixture["charges"][0]
        shares = largest_remainder(
            Decimal(tie_case["charge"]),
            {key: Decimal(value) for key, value in tie_case["weights"].items()},
        )
        for key, value in tie_case["expected"].items():
            self.assertEqual(shares[key], Decimal(value))

        zero_case = self.fixture["charges"][1]
        with self.assertRaises(RuleViolation):
            largest_remainder(
                Decimal(zero_case["charge"]),
                {key: Decimal(value) for key, value in zero_case["weights"].items()},
            )

    def test_fixture_unit_snapshot_and_forecast_rules(self):
        unit = self.fixture["unit_snapshot"]
        base_quantity = normalize_quantity(
            Decimal(unit["quoted_quantity"]),
            Decimal(unit["factor_to_base"]),
        )
        self.assertEqual(base_quantity, Decimal(unit["base_quantity"]))
        self.assertEqual(
            base_quantity - Decimal(unit["order_quantity_piece"]),
            Decimal(unit["expected_remaining_piece"]),
        )
        forecast = self.fixture["forecast"]
        self.assertFalse(forecast["accepted_quotations_in_pipeline"])


class CoreCrmModuleRuleTests(unittest.TestCase):
    def test_follow_up_bucket_boundaries_and_completion(self):
        today = date(2026, 12, 20)
        self.assertEqual(follow_up_bucket(today - timedelta(days=1), today=today), "Overdue")
        self.assertEqual(follow_up_bucket(today, today=today), "Due Today")
        self.assertEqual(follow_up_bucket(today + timedelta(days=7), today=today), "Due Next 7 Days")
        self.assertEqual(follow_up_bucket(today + timedelta(days=8), today=today), "Upcoming")
        self.assertEqual(follow_up_bucket(None, today=today), "Completed/No Date")
        self.assertEqual(
            follow_up_bucket(today - timedelta(days=2), completed_at=today, today=today),
            "Completed/No Date",
        )

    def test_sample_sent_statuses_include_post_dispatch_states(self):
        for status in ("Dispatched", "Delivered", "Feedback Received", "Approved", "Rejected", "Converted"):
            with self.subTest(status=status):
                self.assertTrue(sample_is_sent(status))
        self.assertFalse(sample_is_sent("Requested"))
        self.assertFalse(sample_is_sent("Preparing"))


class AcceptanceHistoryTests(unittest.TestCase):
    def test_withdrawal_does_not_restore_superseded_acceptance(self):
        events = [
            AcceptanceEvent("AE-1", "QTS-1", "QTV-1", "Accepted", 1),
            AcceptanceEvent("AE-2", "QTS-1", "QTV-2", "Accepted", 2),
        ]
        self.assertEqual(current_acceptance(events, "QTS-1").event_id, "AE-2")
        withdrawal = AcceptanceEvent("AE-3", "QTS-1", "QTV-2", "Withdrawn", 3, "AE-2")
        validate_acceptance_event(events, withdrawal)
        events.append(withdrawal)
        self.assertIsNone(current_acceptance(events, "QTS-1"))
        reaccept = AcceptanceEvent("AE-4", "QTS-1", "QTV-1", "Accepted", 4)
        validate_acceptance_event(events, reaccept)
        self.assertEqual(current_acceptance(events + [reaccept], "QTS-1").version_id, "QTV-1")

    def test_rejects_duplicate_sequence_cross_series_and_non_current_withdrawal(self):
        events = [AcceptanceEvent("AE-1", "QTS-1", "QTV-1", "Accepted", 1)]
        invalid = [
            AcceptanceEvent("AE-1", "QTS-1", "QTV-2", "Accepted", 2),
            AcceptanceEvent("AE-2", "QTS-1", "QTV-2", "Accepted", 1),
            AcceptanceEvent("AE-3", "QTS-2", "QTV-1", "Withdrawn", 2, "AE-1"),
        ]
        for event in invalid:
            with self.subTest(event=event):
                with self.assertRaises(RuleViolation):
                    validate_acceptance_event(events, event)

    def test_rejects_duplicate_withdrawal_and_self_reference(self):
        events = [
            AcceptanceEvent("AE-1", "QTS-1", "QTV-1", "Accepted", 1),
            AcceptanceEvent("AE-2", "QTS-1", "QTV-1", "Withdrawn", 2, "AE-1"),
        ]
        with self.assertRaises(RuleViolation):
            validate_acceptance_event(events, AcceptanceEvent("AE-3", "QTS-1", "QTV-1", "Withdrawn", 3, "AE-1"))
        with self.assertRaises(RuleViolation):
            validate_acceptance_event(events, AcceptanceEvent("AE-4", "QTS-1", "QTV-1", "Withdrawn", 3, "AE-4"))

    def test_rejects_draft_acceptance_and_unauthorized_correction(self):
        draft = AcceptanceEvent("AE-1", "QTS-1", "QTV-1", "Accepted", 1, version_submitted=False)
        with self.assertRaises(RuleViolation):
            validate_acceptance_event([], draft)
        correction = AcceptanceEvent("AE-2", "QTS-1", "QTV-1", "Void/Correction", 2, "AE-1", authorized=False)
        with self.assertRaises(RuleViolation):
            validate_acceptance_event([AcceptanceEvent("AE-1", "QTS-1", "QTV-1", "Accepted", 1)], correction)

    def test_rejects_cross_series_acceptance(self):
        event = AcceptanceEvent(
            "AE-1", "QTS-1", "QTV-9", "Accepted", 1,
            version_series_id="QTS-9",
        )
        with self.assertRaises(RuleViolation):
            validate_acceptance_event([], event)


class AllocationAndMoneyTests(unittest.TestCase):
    def test_cross_version_capacity_and_reduction_guard(self):
        self.assertEqual(
            remaining_pool_capacity(Decimal("120"), Decimal("40"), Decimal("0")),
            Decimal("80"),
        )
        with self.assertRaises(RuleViolation):
            remaining_pool_capacity(Decimal("20"), Decimal("40"), Decimal("0"))

    def test_cancel_releases_capacity_and_cannot_over_cancel(self):
        self.assertEqual(
            remaining_pool_capacity(Decimal("100"), Decimal("40"), Decimal("10")),
            Decimal("70"),
        )
        with self.assertRaises(RuleViolation):
            remaining_pool_capacity(Decimal("100"), Decimal("40"), Decimal("41"))

    def test_units_and_net_price_normalize_to_base(self):
        factor = Decimal("12")
        self.assertEqual(normalize_quantity(Decimal("10"), factor), Decimal("120"))
        self.assertEqual(normalize_unit_price(Decimal("120"), factor), Decimal("10"))
        with self.assertRaises(RuleViolation):
            normalize_quantity(Decimal("1"), Decimal("0"))

    def test_largest_remainder_reconciles_and_uses_stable_tie_break(self):
        shares = largest_remainder(
            Decimal("0.02"),
            {"QVL-2": Decimal("1"), "QVL-1": Decimal("1"), "QVL-ZERO": Decimal("0")},
        )
        self.assertEqual(sum(shares.values()), Decimal("0.02"))
        self.assertEqual(shares["QVL-1"], Decimal("0.01"))
        self.assertEqual(shares["QVL-2"], Decimal("0.01"))
        self.assertEqual(shares["QVL-ZERO"], Decimal("0"))

    def test_positive_charge_needs_positive_merchandise(self):
        with self.assertRaises(RuleViolation):
            largest_remainder(Decimal("10"), {"QVL-1": Decimal("0")})

    def test_cumulative_charge_consumption_finishes_exactly_at_line_share(self):
        first = cumulative_charge_consumption(
            Decimal("1.00"), Decimal("0"), Decimal("1"), Decimal("3")
        )
        second = cumulative_charge_consumption(
            Decimal("1.00"), Decimal("1"), Decimal("2"), Decimal("3")
        )
        self.assertEqual(first + second, Decimal("1.00"))

    def test_partial_cancellation_restores_charge_share(self):
        allocated = remaining_charge_share(Decimal("100"), Decimal("100"), Decimal("40"))
        after_canceling_ten = remaining_charge_share(Decimal("100"), Decimal("100"), Decimal("30"))
        self.assertEqual(allocated, Decimal("60.00"))
        self.assertEqual(after_canceling_ten, Decimal("70.00"))
        self.assertEqual(
            remaining_charge_share(
                Decimal("1.00"), Decimal("3"), Decimal("1"),
                rounding_method="Down",
            ),
            Decimal("0.66"),
        )

    def test_forecast_uses_one_pipeline_source(self):
        self.assertEqual(pipeline_value("Lead Estimate", Decimal("80"), Decimal("100")), Decimal("80"))
        self.assertEqual(pipeline_value("Open Quotation", Decimal("80"), Decimal("100")), Decimal("100"))
        self.assertEqual(pipeline_value("Accepted", Decimal("80"), Decimal("100")), Decimal(0))

    def test_cancellation_reverses_booked_value_without_rewriting_original(self):
        self.assertEqual(net_booked(Decimal("440"), Decimal("110")), Decimal("330"))
        with self.assertRaises(RuleViolation):
            net_booked(Decimal("100"), Decimal("101"))

    def test_order_confirmation_revalidates_allocation_inputs(self):
        validate_order_confirmation(
            source_is_current=True,
            quote_currency="USD",
            order_currency="USD",
            quote_product_id="PROD-1",
            order_product_id="PROD-1",
            quote_canonical_unit="Piece",
            order_canonical_unit="Piece",
            quote_conversion_factor=Decimal("12"),
            order_conversion_factor=Decimal("12"),
            remaining_capacity_base=Decimal("80"),
            proposed_quantity_base=Decimal("40"),
        )
        with self.assertRaises(RuleViolation):
            validate_order_confirmation(
                source_is_current=False,
                quote_currency="USD",
                order_currency="USD",
                quote_product_id="PROD-1",
                order_product_id="PROD-1",
                quote_canonical_unit="Piece",
                order_canonical_unit="Piece",
                quote_conversion_factor=Decimal("12"),
                order_conversion_factor=Decimal("12"),
                remaining_capacity_base=Decimal("80"),
                proposed_quantity_base=Decimal("40"),
            )

        with self.assertRaises(RuleViolation):
            validate_order_confirmation(
                source_is_current=True,
                quote_currency="USD",
                order_currency="EUR",
                quote_product_id="PROD-1",
                order_product_id="PROD-1",
                quote_canonical_unit="Piece",
                order_canonical_unit="Piece",
                quote_conversion_factor=Decimal("12"),
                order_conversion_factor=Decimal("12"),
                remaining_capacity_base=Decimal("80"),
                proposed_quantity_base=Decimal("40"),
            )

    def test_cancellation_cannot_exceed_confirmed_uncanceled_quantity(self):
        validate_cancellation(Decimal("40"), Decimal("10"))
        with self.assertRaises(RuleViolation):
            validate_cancellation(Decimal("40"), Decimal("41"))

    def test_pool_revision_rejects_new_capacity_below_allocations(self):
        validate_pool_revision(
            existing_net_allocated_base=Decimal("40"),
            current_accepted_capacity_base=Decimal("120"),
            same_product_scope=True,
            same_canonical_unit=True,
            same_charge_treatment=True,
        )
        with self.assertRaises(RuleViolation):
            validate_pool_revision(
                existing_net_allocated_base=Decimal("40"),
                current_accepted_capacity_base=Decimal("20"),
                same_product_scope=True,
                same_canonical_unit=True,
                same_charge_treatment=True,
            )


if __name__ == "__main__":
    unittest.main()
