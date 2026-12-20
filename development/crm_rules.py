"""Reference implementations for CRM rules used by the repeatable tests."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP
from typing import Iterable


@dataclass(frozen=True)
class AcceptanceEvent:
    event_id: str
    series_id: str
    version_id: str
    event_type: str
    sequence: int
    target_event_id: str = ""
    correction_action: str = ""
    authorized: bool = True
    version_submitted: bool = True
    version_series_id: str = ""


class RuleViolation(ValueError):
    """Raised when an attempted CRM state transition violates a v1 rule."""


FOLLOW_UP_BUCKETS = (
    "Overdue",
    "Due Today",
    "Due Next 7 Days",
    "Upcoming",
    "Completed/No Date",
)
SAMPLE_SENT_STATUSES = frozenset({
    "Dispatched",
    "Delivered",
    "Feedback Received",
    "Approved",
    "Rejected",
    "Converted",
})


def follow_up_bucket(due_date: date | None, completed_at: date | None = None, today: date | None = None) -> str:
    if completed_at is not None or due_date is None:
        return "Completed/No Date"
    current_date = today or date.today()
    if due_date < current_date:
        return "Overdue"
    if due_date == current_date:
        return "Due Today"
    if due_date <= current_date + timedelta(days=7):
        return "Due Next 7 Days"
    return "Upcoming"


def sample_is_sent(status: str) -> bool:
    return status in SAMPLE_SENT_STATUSES


def current_acceptance(events: Iterable[AcceptanceEvent], series_id: str) -> AcceptanceEvent | None:
    series_events = sorted((e for e in events if e.series_id == series_id), key=lambda e: e.sequence)
    accepted = [e for e in series_events if e.event_type == "Accepted"]
    if not accepted:
        return None
    latest = accepted[-1]
    if not latest.authorized or any(
        e.target_event_id == latest.event_id
        and (e.event_type == "Withdrawn" or e.correction_action == "Void")
        for e in series_events
    ):
        return None
    return latest


def validate_acceptance_event(existing: list[AcceptanceEvent], new: AcceptanceEvent) -> None:
    if not new.event_id or any(e.event_id == new.event_id for e in existing):
        raise RuleViolation("event ID must be non-empty and unique")
    prior = [e for e in existing if e.series_id == new.series_id]
    if prior and new.sequence <= max(e.sequence for e in prior):
        raise RuleViolation("event sequence must increase within the series")
    if any(e.sequence == new.sequence and e.series_id == new.series_id for e in existing):
        raise RuleViolation("event sequence must be unique within the series")
    if new.target_event_id == new.event_id:
        raise RuleViolation("event cannot reference itself")
    if new.event_type == "Accepted":
        if not new.version_submitted:
            raise RuleViolation("only an eligible submitted version can be accepted")
        if new.version_series_id and new.version_series_id != new.series_id:
            raise RuleViolation("acceptance version must belong to the same quotation series")
        return
    if new.event_type == "Withdrawn":
        target = next((e for e in existing if e.event_id == new.target_event_id), None)
        if target is None or target.event_type != "Accepted":
            raise RuleViolation("withdrawal must reference an existing accepted event")
        if target.series_id != new.series_id:
            raise RuleViolation("withdrawal reference must be in the same series")
        if any(e.event_type == "Withdrawn" and e.target_event_id == target.event_id for e in existing):
            raise RuleViolation("acceptance has already been withdrawn")
        if current_acceptance(existing, new.series_id) != target:
            raise RuleViolation("only the current acceptance may be withdrawn")
        return
    if new.event_type == "Void/Correction":
        target = next((e for e in existing if e.event_id == new.target_event_id), None)
        if target is None or target.series_id != new.series_id:
            raise RuleViolation("correction must reference an existing event in this series")
        if not new.authorized:
            raise RuleViolation("correction requires configured authorization")
        return
    raise RuleViolation("unknown acceptance event type")


def remaining_pool_capacity(
    accepted_capacity_base: Decimal,
    confirmed_allocations_base: Decimal,
    canceled_quantity_base: Decimal,
) -> Decimal:
    if min(accepted_capacity_base, confirmed_allocations_base, canceled_quantity_base) < 0:
        raise RuleViolation("quantities cannot be negative")
    net = confirmed_allocations_base - canceled_quantity_base
    if net < 0:
        raise RuleViolation("canceled quantity cannot exceed confirmed allocations")
    remaining = accepted_capacity_base - net
    if remaining < 0:
        raise RuleViolation("accepted capacity cannot be below net confirmed allocations")
    return remaining


def normalize_quantity(quantity: Decimal, factor_to_base: Decimal) -> Decimal:
    if quantity < 0 or factor_to_base <= 0:
        raise RuleViolation("quantity must be non-negative and conversion factor positive")
    return quantity * factor_to_base


def normalize_unit_price(net_unit_price: Decimal, factor_to_base: Decimal) -> Decimal:
    if factor_to_base <= 0:
        raise RuleViolation("conversion factor must be positive")
    return net_unit_price / factor_to_base


def largest_remainder(
    total: Decimal,
    weights: dict[str, Decimal],
    minor_unit: Decimal = Decimal("0.01"),
) -> dict[str, Decimal]:
    if total < 0 or minor_unit <= 0:
        raise RuleViolation("charge and minor unit must be non-negative/positive")
    eligible = {key: value for key, value in weights.items() if value > 0}
    subtotal = sum(eligible.values(), Decimal(0))
    if total > 0 and subtotal <= 0:
        raise RuleViolation("positive fixed charge requires positive merchandise subtotal")
    if total == 0:
        return {key: Decimal(0) for key in weights}
    raw_minor = {key: total * value / subtotal / minor_unit for key, value in eligible.items()}
    floors = {key: value.to_integral_value(rounding=ROUND_DOWN) for key, value in raw_minor.items()}
    total_minor = (total / minor_unit).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    remainder = int(total_minor - sum(floors.values()))
    order = sorted(raw_minor, key=lambda key: (-(raw_minor[key] - floors[key]), key))
    for key in order[:remainder]:
        floors[key] += 1
    result = {key: floors[key] * minor_unit for key in eligible}
    for key, weight in weights.items():
        if weight <= 0:
            result[key] = Decimal(0)
    return result


def cumulative_charge_consumption(
    original_line_share: Decimal,
    prior_allocated_base: Decimal,
    new_allocated_base: Decimal,
    accepted_quantity_base: Decimal,
    minor_unit: Decimal = Decimal("0.01"),
    rounding_method: str = "Half away from zero",
) -> Decimal:
    if accepted_quantity_base <= 0 or min(prior_allocated_base, new_allocated_base) < 0:
        raise RuleViolation("accepted quantity must be positive and allocations non-negative")
    if prior_allocated_base + new_allocated_base > accepted_quantity_base:
        raise RuleViolation("allocation exceeds accepted quantity")
    before = round_money(original_line_share * prior_allocated_base / accepted_quantity_base, minor_unit, rounding_method)
    after = round_money(original_line_share * (prior_allocated_base + new_allocated_base) / accepted_quantity_base, minor_unit, rounding_method)
    return after - before


def remaining_charge_share(
    original_line_share: Decimal,
    pool_capacity_base: Decimal,
    net_allocated_base: Decimal,
    minor_unit: Decimal = Decimal("0.01"),
    rounding_method: str = "Half away from zero",
) -> Decimal:
    if original_line_share < 0 or pool_capacity_base < 0 or net_allocated_base < 0 or minor_unit <= 0:
        raise RuleViolation("charge, capacity, and allocation values must be non-negative")
    if net_allocated_base > pool_capacity_base:
        raise RuleViolation("allocations exceed current pool capacity")
    if pool_capacity_base == 0:
        return Decimal(0)
    remaining = original_line_share * (pool_capacity_base - net_allocated_base) / pool_capacity_base
    return round_money(remaining, minor_unit, rounding_method)


def pipeline_value(source: str, lead_estimate_base: Decimal, open_quote_base: Decimal) -> Decimal:
    if source == "Lead Estimate":
        return lead_estimate_base
    if source == "Open Quotation":
        return open_quote_base
    return Decimal(0)


def net_booked(original_confirmed_value: Decimal, cancellation_reversals: Decimal) -> Decimal:
    net = original_confirmed_value - cancellation_reversals
    if net < 0:
        raise RuleViolation("cancellation reversals exceed original confirmed value")
    return net


def validate_order_confirmation(
    *,
    source_is_current: bool,
    quote_currency: str,
    order_currency: str,
    quote_product_id: str,
    order_product_id: str,
    quote_canonical_unit: str,
    order_canonical_unit: str,
    quote_conversion_factor: Decimal,
    order_conversion_factor: Decimal,
    remaining_capacity_base: Decimal,
    proposed_quantity_base: Decimal,
) -> None:
    if not source_is_current:
        raise RuleViolation("order must reference the current accepted quotation version")
    if not quote_currency or quote_currency != order_currency:
        raise RuleViolation("quotation and order currencies must match in v1")
    if not quote_product_id or quote_product_id != order_product_id:
        raise RuleViolation("order and quotation products must match")
    if not quote_canonical_unit or quote_canonical_unit != order_canonical_unit:
        raise RuleViolation("quotation and order canonical units must match")
    if quote_conversion_factor <= 0 or order_conversion_factor <= 0:
        raise RuleViolation("unit conversion factors must be positive")
    if proposed_quantity_base < 0:
        raise RuleViolation("allocation quantity cannot be negative")
    if proposed_quantity_base > remaining_capacity_base:
        raise RuleViolation("allocation exceeds remaining pool capacity")


def validate_cancellation(
    confirmed_uncanceled_quantity_base: Decimal,
    proposed_canceled_quantity_base: Decimal,
) -> None:
    if confirmed_uncanceled_quantity_base < 0 or proposed_canceled_quantity_base < 0:
        raise RuleViolation("confirmed and canceled quantities cannot be negative")
    if proposed_canceled_quantity_base > confirmed_uncanceled_quantity_base:
        raise RuleViolation("cancellation exceeds confirmed uncanceled quantity")


def validate_pool_revision(
    *,
    existing_net_allocated_base: Decimal,
    current_accepted_capacity_base: Decimal,
    same_product_scope: bool,
    same_canonical_unit: bool,
    same_charge_treatment: bool,
) -> None:
    if existing_net_allocated_base < 0:
        raise RuleViolation("existing net allocated quantity cannot be negative")
    if current_accepted_capacity_base < 0:
        raise RuleViolation("new pool capacity cannot be negative")
    if current_accepted_capacity_base < existing_net_allocated_base:
        raise RuleViolation("new accepted capacity cannot be below existing net allocations")
    if not same_product_scope or not same_canonical_unit or not same_charge_treatment:
        raise RuleViolation("materially changed pool scope requires a separate pool")


def round_money(
    amount: Decimal,
    minor_unit: Decimal = Decimal("0.01"),
    rounding_method: str = "Half away from zero",
) -> Decimal:
    if rounding_method not in {"Half away from zero", "Down"}:
        raise RuleViolation(f"unsupported rounding method: {rounding_method}")
    rounding = ROUND_DOWN if rounding_method == "Down" else ROUND_HALF_UP
    return (amount / minor_unit).quantize(Decimal("1"), rounding=rounding) * minor_unit
