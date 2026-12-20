#!/usr/bin/env python3
"""Build a dependency-free Excel workbook template usable in Google Sheets."""

from __future__ import annotations

import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from workbook_schema import LISTS, SHEETS

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "deliverables" / "excel" / "global-buyer-crm-v1.xlsx"
ROWS = 201
PRIMARY_KEYS = {
    "Buyers": "BuyerID", "Contacts": "ContactID", "Leads": "LeadID",
    "Products": "ProductID", "LeadProductInterests": "LeadProductInterestID",
    "Activities": "ActivityID", "QuotationSeries": "QuotationSeriesID",
    "QuotationVersions": "QuotationVersionID", "QuotationVersionLines": "QuotationVersionLineID",
    "AllocationPools": "QuotationSeriesLineID", "AcceptanceHistory": "AcceptanceEventID",
    "ExchangeRateSnapshots": "ExchangeRateSnapshotID", "UnitConversionSnapshots": "UnitConversionSnapshotID",
    "QuoteCharges": "QuoteChargeID", "QuoteLineChargeShares": "QuoteLineChargeShareID",
    "Orders": "OrderID", "OrderLines": "OrderLineID", "Allocations": "AllocationID",
    "OrderCharges": "OrderChargeID", "CancellationEvents": "CancellationEventID",
    "CancellationLineReversals": "CancellationReversalID", "Decisions": "DecisionID",
}
APPEND_ONLY_SHEETS = {
    "AcceptanceHistory",
    "ExchangeRateSnapshots",
    "UnitConversionSnapshots",
    "CancellationEvents",
    "CancellationLineReversals",
}
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_REL_DOC)


def tag(name: str) -> str:
    return f"{{{NS_MAIN}}}{name}"


def col_name(index: int) -> str:
    result = ""
    while index:
        index, rem = divmod(index - 1, 26)
        result = chr(65 + rem) + result
    return result


def money_round(expression: str, precision: str, method: str) -> str:
    return f'IF({method}="Down",ROUNDDOWN({expression},{precision}),ROUND({expression},{precision}))'


def is_date_field(field: str) -> bool:
    return field.endswith("Date") or field.endswith("At") or field in {"EffectiveDate", "ApprovedAt"}


def is_percent_field(field: str) -> bool:
    return field == "Probability"


def is_numeric_field(field: str) -> bool:
    tokens = ("Amount", "Value", "Price", "Quantity", "Factor", "Rate", "Subtotal", "Total", "Precision", "Sequence", "Rank", "MOQ", "Share", "Capacity", "Allocated", "Consumed", "Remainder")
    return any(token in field for token in tokens) or field in {"Probability", "DefaultNetPrice"}


def is_integer_field(field: str) -> bool:
    return any(token in field for token in ("Precision", "Sequence", "Rank", "VersionNumber"))


def input_style(field: str, locked: bool = False) -> int:
    if is_date_field(field):
        return 9 if locked else 5
    if is_percent_field(field):
        return 10 if locked else 6
    if is_integer_field(field):
        return 12 if locked else 11
    if is_numeric_field(field):
        return 8 if locked else 4
    return 0 if locked else 3


def formula_style(field: str) -> int:
    if is_integer_field(field):
        return 12
    return 7 if is_numeric_field(field) else 2


def formula_for(sheet: str, column: str, row: int, columns: list[str]) -> str | None:
    idx = {name.replace(" [DERIVED]", ""): i + 1 for i, name in enumerate(columns)}
    c = {name: col_name(index) for name, index in idx.items()}
    if sheet == "Leads" and column == "LeadEstimateBase":
        return f'=IF(OR({c["LeadEstimateTransaction"]}{row}="",{c["ExchangeRateToBaseSnapshot"]}{row}=""),"",{c["LeadEstimateTransaction"]}{row}*{c["ExchangeRateToBaseSnapshot"]}{row})'
    if sheet == "Leads" and column == "PipelineAmountBase":
        return f'=IF({c["PipelineValueSource"]}{row}="Lead Estimate",{c["LeadEstimateBase"]}{row},IF({c["PipelineValueSource"]}{row}="Open Quotation",IFERROR(INDEX(QuotationVersions!$O$2:$O${ROWS},MATCH({c["ActiveOpenQuotationVersionID"]}{row},QuotationVersions!$A$2:$A${ROWS},0)),0),""))'
    if sheet == "Leads" and column == "PipelineWeightedBase":
        return f'=IFERROR({c["PipelineAmountBase"]}{row}*{c["Probability"]}{row},"")'
    if sheet == "QuotationVersions" and column == "VersionTotalTransaction":
        return f'=SUMIF(QuotationVersionLines!$B$2:$B${ROWS},A{row},QuotationVersionLines!$L$2:$L${ROWS})+SUMIFS(QuoteCharges!$E$2:$E${ROWS},QuoteCharges!$B$2:$B${ROWS},A{row},QuoteCharges!$D$2:$D${ROWS},"FixedSeparateApportioned")'
    if sheet == "QuotationVersions" and column == "VersionTotalBase":
        return f'=IFERROR({c["VersionTotalTransaction"]}{row}*{c["ExchangeRateToBase"]}{row},"")'
    if sheet == "QuotationVersionLines" and column == "QuantityBase":
        return f'=IF(OR(E{row}="",H{row}=""),"",E{row}*H{row})'
    if sheet == "QuotationVersionLines" and column == "NetPricePerBaseUnit":
        return f'=IFERROR(J{row}/H{row},"")'
    if sheet == "QuotationVersionLines" and column == "LineMerchandiseValueTransaction":
        currency = f'INDEX(QuotationVersions!$G$2:$G${ROWS},MATCH(B{row},QuotationVersions!$A$2:$A${ROWS},0))'
        precision = f'INDEX(CurrencyRules!$B$2:$B${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        method = f'INDEX(CurrencyRules!$C$2:$C${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        return f'=IFERROR({money_round(f"I{row}*K{row}", precision, method)},"")'
    if sheet == "QuotationVersionLines" and column == "AcceptanceCapacityCheck":
        pool_series = f'INDEX(AllocationPools!$B$2:$B${ROWS},MATCH(C{row},AllocationPools!$A$2:$A${ROWS},0))'
        version_series = f'INDEX(QuotationVersions!$B$2:$B${ROWS},MATCH(B{row},QuotationVersions!$A$2:$A${ROWS},0))'
        wrong_product = f'COUNTIFS($B$2:$B${ROWS},B{row},$C$2:$C${ROWS},C{row},$D$2:$D${ROWS},"<>"&INDEX(AllocationPools!$C$2:$C${ROWS},MATCH(C{row},AllocationPools!$A$2:$A${ROWS},0)))'
        wrong_unit = f'COUNTIFS($B$2:$B${ROWS},B{row},$C$2:$C${ROWS},C{row},$G$2:$G${ROWS},"<>"&INDEX(AllocationPools!$D$2:$D${ROWS},MATCH(C{row},AllocationPools!$A$2:$A${ROWS},0)))'
        wrong_charge = f'COUNTIFS($B$2:$B${ROWS},B{row},$C$2:$C${ROWS},C{row},$M$2:$M${ROWS},"<>"&INDEX(AllocationPools!$T$2:$T${ROWS},MATCH(C{row},AllocationPools!$A$2:$A${ROWS},0)))'
        candidate_capacity = f'SUMIFS($I$2:$I${ROWS},$B$2:$B${ROWS},B{row},$C$2:$C${ROWS},C{row})'
        net_allocated = f'SUMIFS(Allocations!$O$2:$O${ROWS},Allocations!$G$2:$G${ROWS},C{row})'
        price_equal = f'MAXIFS($K$2:$K${ROWS},$B$2:$B${ROWS},B{row},$C$2:$C${ROWS},C{row})=MINIFS($K$2:$K${ROWS},$B$2:$B${ROWS},B{row},$C$2:$C${ROWS},C{row})'
        return f'=IF(A{row}="","",IF(OR(C{row}="",COUNTIF(AllocationPools!$A$2:$A${ROWS},C{row})=0),"BLOCK: POOL REQUIRED/MISSING",IF({version_series}<>{pool_series},"BLOCK: CROSS-SERIES POOL",IF(OR(H{row}<=0,I{row}=""),"BLOCK: UNIT CONVERSION",IF(AND({wrong_product}=0,{wrong_unit}=0,{wrong_charge}=0,{price_equal},{candidate_capacity}>={net_allocated}),"OK","BLOCK: SCOPE/PRICE/CAPACITY")))))'
    if sheet == "QuotationSeries" and column == "CurrentAcceptedVersionID":
        return f'=IFERROR(LOOKUP(2,1/((AcceptanceHistory!$B$2:$B${ROWS}=A{row})*(AcceptanceHistory!$O$2:$O${ROWS}="Current")),AcceptanceHistory!$C$2:$C${ROWS}),"")'
    if sheet == "QuotationSeries" and column == "CurrentAcceptanceEventID":
        return f'=IFERROR(LOOKUP(2,1/((AcceptanceHistory!$B$2:$B${ROWS}=A{row})*(AcceptanceHistory!$O$2:$O${ROWS}="Current")),AcceptanceHistory!$A$2:$A${ROWS}),"")'
    if sheet == "AcceptanceHistory" and column == "EventValidation":
        return f'=IF(A{row}="","",IF(COUNTIF($A$2:$A${ROWS},A{row})>1,"DUPLICATE ID",IF(COUNTIFS($B$2:$B${ROWS},B{row},$E$2:$E${ROWS},E{row})>1,"DUPLICATE SEQUENCE",IF(AND(D{row}="Accepted",COUNTIFS(QuotationVersions!$A$2:$A${ROWS},C{row},QuotationVersions!$B$2:$B${ROWS},B{row},QuotationVersions!$D$2:$D${ROWS},"<>Draft")=0),"VERSION NOT SUBMITTED",IF(AND(D{row}="Accepted",OR(COUNTIF(QuotationVersionLines!$B$2:$B${ROWS},C{row})=0,COUNTIFS(QuotationVersionLines!$B$2:$B${ROWS},C{row},QuotationVersionLines!$O$2:$O${ROWS},"BLOCK*")>0)),"BLOCK: VERSION POOL CHECK",IF(AND(D{row}="Withdrawn",OR(J{row}="",COUNTIF($A$2:$A${ROWS},J{row})=0)),"INVALID WITHDRAWAL REF","REVIEW WITH AUTHORIZED CONFIRMER"))))))'
    if sheet == "AcceptanceHistory" and column == "IsCurrentAcceptance":
        return f'=IF(AND(D{row}="Accepted",E{row}=MAXIFS($E$2:$E${ROWS},$B$2:$B${ROWS},B{row},$D$2:$D${ROWS},"Accepted"),COUNTIF($J$2:$J${ROWS},A{row})=0,COUNTIFS($K$2:$K${ROWS},A{row},$L$2:$L${ROWS},"Void")=0),"Current","")'
    if sheet == "QuoteCharges" and column == "EligibleMerchandiseSubtotal":
        return f'=SUMIFS(QuotationVersionLines!$L$2:$L${ROWS},QuotationVersionLines!$B$2:$B${ROWS},B{row},QuotationVersionLines!$L$2:$L${ROWS},">0")'
    if sheet == "QuoteCharges" and column == "ChargeValidation":
        return f'=IF(A{row}="","",IF(AND(E{row}>0,D{row}="FixedSeparateApportioned",G{row}<=0),"BLOCK: NO ELIGIBLE MERCHANDISE",IF(AND(D{row}="IncludedInUnitPrice",E{row}<>0),"BLOCK: DUPLICATE INCLUDED CHARGE","Review treatment"))))'
    if sheet == "Orders" and column == "OrderTotalTransaction":
        return f'=SUMIF(OrderLines!$B$2:$B${ROWS},A{row},OrderLines!$K$2:$K${ROWS})+SUMIF(OrderCharges!$B$2:$B${ROWS},A{row},OrderCharges!$D$2:$D${ROWS})'
    if sheet == "Orders" and column == "OrderTotalBase":
        return f'=IFERROR({c["OrderTotalTransaction"]}{row}*{c["ExchangeRateToBase"]}{row},"")'
    if sheet == "OrderLines" and column == "QuantityBase":
        return f'=IF(OR(D{row}="",G{row}=""),"",D{row}*G{row})'
    if sheet == "OrderLines" and column == "NetPricePerBaseUnit":
        return f'=IFERROR(I{row}/G{row},"")'
    if sheet == "OrderLines" and column == "LineMerchandiseValueTransaction":
        currency = f'INDEX(Orders!$I$2:$I${ROWS},MATCH(B{row},Orders!$A$2:$A${ROWS},0))'
        precision = f'INDEX(CurrencyRules!$B$2:$B${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        method = f'INDEX(CurrencyRules!$C$2:$C${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        return f'=IFERROR({money_round(f"H{row}*J{row}", precision, method)},"")'
    if sheet == "Allocations" and column == "AllocatedMerchandiseValueTransaction":
        return f'=IFERROR(H{row}*I{row},"")'
    if sheet == "Allocations" and column == "CanceledQuantityBase":
        return f'=SUMIF(CancellationLineReversals!$E$2:$E${ROWS},A{row},CancellationLineReversals!$F$2:$F${ROWS})'
    if sheet == "Allocations" and column == "NetAllocatedQuantityBase":
        return f'=IF(OR(L{row}="Confirmed",L{row}="Canceled"),H{row}-N{row},0)'
    if sheet == "Allocations" and column == "CapacityCheck":
        return f'=IFERROR(IF(INDEX(AllocationPools!$S$2:$S${ROWS},MATCH(G{row},AllocationPools!$A$2:$A${ROWS},0))<>"OK","BLOCK: POOL TERMS INCOMPATIBLE",IF(N{row}>H{row},"BLOCK: CANCELED > ALLOCATED",IF(L{row}="Draft",IF(SUMIFS($O$2:$O${ROWS},$G$2:$G${ROWS},G{row})+H{row}<=INDEX(AllocationPools!$L$2:$L${ROWS},MATCH(G{row},AllocationPools!$A$2:$A${ROWS},0)),"DRAFT — AVAILABLE; DOES NOT RESERVE","BLOCK: PROPOSED QTY EXCEEDS CAPACITY"),IF(OR(L{row}="Confirmed",L{row}="Canceled"),IF(SUMIFS($O$2:$O${ROWS},$G$2:$G${ROWS},G{row})<=INDEX(AllocationPools!$L$2:$L${ROWS},MATCH(G{row},AllocationPools!$A$2:$A${ROWS},0)),"OK — RECHECK AT CONFIRMATION","BLOCK: POOL CAPACITY EXCEEDED"),"NOT ALLOCATING")))),"BLOCK: POOL NOT FOUND")'
    if sheet == "AllocationPools" and column == "CurrentAcceptedCapacityBase":
        return f'=IFERROR(SUMIFS(QuotationVersionLines!$I$2:$I${ROWS},QuotationVersionLines!$C$2:$C${ROWS},A{row},QuotationVersionLines!$B$2:$B${ROWS},INDEX(QuotationSeries!$I$2:$I${ROWS},MATCH(B{row},QuotationSeries!$A$2:$A${ROWS},0))),0)'
    if sheet == "AllocationPools" and column == "NetAllocatedQuantityBase":
        return f'=SUMIFS(Allocations!$O$2:$O${ROWS},Allocations!$G$2:$G${ROWS},A{row})'
    if sheet == "AllocationPools" and column == "RemainingCapacityBase":
        return f'=L{row}-M{row}'
    if sheet == "AllocationPools" and column == "CurrentNetPricePerBaseUnit":
        return f'=IFERROR(AVERAGEIFS(QuotationVersionLines!$K$2:$K${ROWS},QuotationVersionLines!$C$2:$C${ROWS},A{row},QuotationVersionLines!$B$2:$B${ROWS},INDEX(QuotationSeries!$I$2:$I${ROWS},MATCH(B{row},QuotationSeries!$A$2:$A${ROWS},0))),0)'
    if sheet == "AllocationPools" and column == "RemainingMerchandiseValueBase":
        version = f'INDEX(QuotationSeries!$I$2:$I${ROWS},MATCH(B{row},QuotationSeries!$A$2:$A${ROWS},0))'
        currency = f'INDEX(QuotationVersions!$G$2:$G${ROWS},MATCH({version},QuotationVersions!$A$2:$A${ROWS},0))'
        precision = f'INDEX(CurrencyRules!$B$2:$B${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        method = f'INDEX(CurrencyRules!$C$2:$C${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        rate = f'INDEX(QuotationVersions!$J$2:$J${ROWS},MATCH({version},QuotationVersions!$A$2:$A${ROWS},0))'
        return f'=IFERROR({money_round(f"N{row}*O{row}", precision, method)}*{rate},0)'
    if sheet == "AllocationPools" and column == "RemainingChargeShareBase":
        return f'=IFERROR(SUMIFS(QuoteLineChargeShares!$L$2:$L${ROWS},QuoteLineChargeShares!$E$2:$E${ROWS},A{row},QuoteLineChargeShares!$C$2:$C${ROWS},INDEX(QuotationSeries!$I$2:$I${ROWS},MATCH(B{row},QuotationSeries!$A$2:$A${ROWS},0)))*INDEX(QuotationVersions!$J$2:$J${ROWS},MATCH(INDEX(QuotationSeries!$I$2:$I${ROWS},MATCH(B{row},QuotationSeries!$A$2:$A${ROWS},0)),QuotationVersions!$A$2:$A${ROWS},0)),0)'
    if sheet == "AllocationPools" and column == "RemainingAcceptedValueBase":
        return f'=P{row}+Q{row}'
    if sheet == "AllocationPools" and column == "PoolCompatibilityCheck":
        version = f'INDEX(QuotationSeries!$I$2:$I${ROWS},MATCH(B{row},QuotationSeries!$A$2:$A${ROWS},0))'
        return f'=IF({version}="","NO CURRENT ACCEPTANCE",IF(COUNTIFS(QuotationVersionLines!$C$2:$C${ROWS},A{row},QuotationVersionLines!$B$2:$B${ROWS},{version})=0,"BLOCK: NO CURRENT VERSION LINES",IF(AND(COUNTIFS(QuotationVersionLines!$C$2:$C${ROWS},A{row},QuotationVersionLines!$B$2:$B${ROWS},{version},QuotationVersionLines!$D$2:$D${ROWS},"<>"&C{row})=0,COUNTIFS(QuotationVersionLines!$C$2:$C${ROWS},A{row},QuotationVersionLines!$B$2:$B${ROWS},{version},QuotationVersionLines!$G$2:$G${ROWS},"<>"&D{row})=0,COUNTIFS(QuotationVersionLines!$C$2:$C${ROWS},A{row},QuotationVersionLines!$B$2:$B${ROWS},{version},QuotationVersionLines!$M$2:$M${ROWS},"<>"&T{row})=0,MAXIFS(QuotationVersionLines!$K$2:$K${ROWS},QuotationVersionLines!$C$2:$C${ROWS},A{row},QuotationVersionLines!$B$2:$B${ROWS},{version})=MINIFS(QuotationVersionLines!$K$2:$K${ROWS},QuotationVersionLines!$C$2:$C${ROWS},A{row},QuotationVersionLines!$B$2:$B${ROWS},{version})),"OK","BLOCK: PRODUCT/UNIT/PRICE/CHARGE MISMATCH")))'
    if sheet == "CancellationLineReversals" and column == "CanceledMerchandiseValueTransaction":
        currency = f'INDEX(Orders!$I$2:$I${ROWS},MATCH(C{row},Orders!$A$2:$A${ROWS},0))'
        precision = f'INDEX(CurrencyRules!$B$2:$B${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        method = f'INDEX(CurrencyRules!$C$2:$C${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        return f'=IFERROR({money_round(f"F{row}*INDEX(OrderLines!$J$2:$J${ROWS},MATCH(D{row},OrderLines!$A$2:$A${ROWS},0))", precision, method)},"")'
    if sheet == "CancellationLineReversals" and column == "CanceledValueBase":
        return f'=IFERROR((G{row}+H{row})*J{row},"")'
    if sheet == "CancellationLineReversals" and column == "ReleasedPoolQuantityBase":
        return f'=IFERROR(F{row},"")'
    if sheet == "CancellationLineReversals" and column == "ReversalValidation":
        return f'=IF(A{row}="","",IF(SUMIFS($F$2:$F${ROWS},$D$2:$D${ROWS},D{row})>SUMIF(Allocations!$C$2:$C${ROWS},D{row},Allocations!$H$2:$H${ROWS}),"BLOCK: CANCELED QTY EXCEEDS CONFIRMED","REVIEW ORDER / EVENT REFERENCES"))'
    if sheet == "QuoteLineChargeShares" and column == "RawLineChargeShareTransaction":
        return f'=IFERROR(IF(INDEX(QuoteCharges!$D$2:$D${ROWS},MATCH(B{row},QuoteCharges!$A$2:$A${ROWS},0))="FixedSeparateApportioned",INDEX(QuoteCharges!$E$2:$E${ROWS},MATCH(B{row},QuoteCharges!$A$2:$A${ROWS},0))*INDEX(QuotationVersionLines!$L$2:$L${ROWS},MATCH(D{row},QuotationVersionLines!$A$2:$A${ROWS},0))/INDEX(QuoteCharges!$G$2:$G${ROWS},MATCH(B{row},QuoteCharges!$A$2:$A${ROWS},0)),0),0)'
    if sheet == "QuoteLineChargeShares" and column == "RoundedDownChargeShareTransaction":
        precision = f'INDEX(CurrencyRules!$B$2:$B${ROWS},MATCH(INDEX(QuoteCharges!$F$2:$F${ROWS},MATCH(B{row},QuoteCharges!$A$2:$A${ROWS},0)),CurrencyRules!$A$2:$A${ROWS},0))'
        return f'=IFERROR(ROUNDDOWN(F{row},{precision}),"")'
    if sheet == "QuoteLineChargeShares" and column == "Remainder":
        return f'=IF(F{row}="","",F{row}-G{row})'
    if sheet == "QuoteLineChargeShares" and column == "RoundingRemainderRank":
        return f'=IF(F{row}=0,"",COUNTIFS($B$2:$B${ROWS},B{row},$H$2:$H${ROWS},">"&H{row})+COUNTIFS($B$2:$B${ROWS},B{row},$H$2:$H${ROWS},H{row},$D$2:$D${ROWS},"<"&D{row})+1)'
    if sheet == "QuoteLineChargeShares" and column == "OriginalLineChargeShareTransaction":
        precision = f'INDEX(CurrencyRules!$B$2:$B${ROWS},MATCH(INDEX(QuoteCharges!$F$2:$F${ROWS},MATCH(B{row},QuoteCharges!$A$2:$A${ROWS},0)),CurrencyRules!$A$2:$A${ROWS},0))'
        charge = f'INDEX(QuoteCharges!$E$2:$E${ROWS},MATCH(B{row},QuoteCharges!$A$2:$A${ROWS},0))'
        leftover = f'ROUND(({charge}-SUMIF($B$2:$B${ROWS},B{row},$G$2:$G${ROWS}))*10^{precision},0)'
        return f'=IF(F{row}=0,0,IFERROR(G{row}+IF(I{row}<={leftover},1/10^{precision},0),""))'
    if sheet == "QuoteLineChargeShares" and column == "ConsumedChargeShareTransaction":
        return f'=IF(J{row}="","",J{row}-L{row})'
    if sheet == "QuoteLineChargeShares" and column == "RemainingChargeShareTransaction":
        currency = f'INDEX(QuoteCharges!$F$2:$F${ROWS},MATCH(B{row},QuoteCharges!$A$2:$A${ROWS},0))'
        precision = f'INDEX(CurrencyRules!$B$2:$B${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        method = f'INDEX(CurrencyRules!$C$2:$C${ROWS},MATCH({currency},CurrencyRules!$A$2:$A${ROWS},0))'
        current_version = f'INDEX(QuotationSeries!$I$2:$I${ROWS},MATCH(INDEX(QuotationVersions!$B$2:$B${ROWS},MATCH(C{row},QuotationVersions!$A$2:$A${ROWS},0)),QuotationSeries!$A$2:$A${ROWS},0))'
        consumed_ratio = f'J{row}*INDEX(AllocationPools!$N$2:$N${ROWS},MATCH(E{row},AllocationPools!$A$2:$A${ROWS},0))/INDEX(AllocationPools!$L$2:$L${ROWS},MATCH(E{row},AllocationPools!$A$2:$A${ROWS},0))'
        return f'=IFERROR(IF(C{row}={current_version},{money_round(consumed_ratio, precision, method)},0),"")'
    return None


def xml_cell(row: ET.Element, ref: str, value: str, style: int = 0, formula: bool = False) -> None:
    cell = ET.SubElement(row, tag("c"), {"r": ref, "s": str(style)})
    if formula:
        ET.SubElement(cell, tag("f")).text = value.lstrip("=")
        ET.SubElement(cell, tag("v"))
    else:
        cell.set("t", "inlineStr")
        inline = ET.SubElement(cell, tag("is"))
        ET.SubElement(inline, tag("t")).text = value


def xml_input_cell(row: ET.Element, ref: str, value: str, field: str, locked: bool = False) -> None:
    style = input_style(field, locked)
    if is_numeric_field(field) and value != "":
        try:
            numeric = float(value)
        except ValueError:
            xml_cell(row, ref, value, style)
        else:
            cell = ET.SubElement(row, tag("c"), {"r": ref, "s": str(style)})
            ET.SubElement(cell, tag("v")).text = str(int(numeric)) if numeric.is_integer() else str(numeric)
    else:
        xml_cell(row, ref, value, style)


def column_index(columns: list[str], field: str) -> int:
    for index, name in enumerate(columns, 1):
        if name.split(" [")[0] == field:
            return index
    raise KeyError(field)


def data_validations(root: ET.Element, sheet_name: str, columns: list[str]) -> None:
    validations: list[tuple[str, str, str]] = []
    for colnum, field in enumerate(columns, 1):
        base_name = field.split(" [")[0]
        list_aliases = {
            "VersionStatus": "QuotationVersionStatus",
            "EventType": "AcceptanceEventType",
            "PoolChargeTreatment": "ChargeTreatment",
            "CountryCode": "Countries",
            "TransactionCurrency": "CurrencyCodes",
            "BaseCurrency": "CurrencyCodes",
            "DefaultCurrency": "CurrencyCodes",
        }
        list_name = list_aliases.get(base_name, base_name)
        if list_name in LISTS:
            values = LISTS[list_name]
            source = '"' + ",".join(values) + '"'
            validations.append(("list", f"{col_name(colnum)}2:{col_name(colnum)}{ROWS}", source))
    fk_targets = {
        "BuyerID": "BuyerIDs",
        "LeadID": "LeadIDs",
        "ProductID": "ProductIDs",
        "ContactID": "ContactIDs",
        "QuotationSeriesID": "QuotationSeriesIDs",
        "QuotationVersionID": "QuotationVersionIDs",
        "QuotationSeriesLineID": "QuotationSeriesLineIDs",
        "OrderID": "OrderIDs",
        "OrderLineID": "OrderLineIDs",
        "QuotationVersionLineID": "QuotationVersionLineIDs",
        "AcceptanceEventID": "AcceptanceEventIDs",
        "QuotationAcceptanceEventID": "AcceptanceEventIDs",
        "WithdrawsAcceptanceEventID": "AcceptanceEventIDs",
        "CorrectsEventID": "AcceptanceEventIDs",
        "ExchangeRateSnapshotID": "ExchangeRateSnapshotIDs",
    }
    for colnum, field in enumerate(columns, 1):
        base_name = field.split(" [")[0]
        if base_name in fk_targets and PRIMARY_KEYS.get(sheet_name) != base_name:
            validations.append(("list", f"{col_name(colnum)}2:{col_name(colnum)}{ROWS}", f"={fk_targets[base_name]}"))
        if PRIMARY_KEYS.get(sheet_name) == base_name:
            cell_col = col_name(colnum)
            validations.append(("custom", f"{cell_col}2:{cell_col}{ROWS}", f'=OR({cell_col}2="",AND(ISTEXT({cell_col}2),COUNTIF(${cell_col}$2:${cell_col}${ROWS},{cell_col}2)=1))'))
        if base_name.endswith("FactorSnapshot") or base_name in {"QuotedUnitToBaseFactorSnapshot", "FactorToBase"}:
            validations.append(("decimalPositive", f"{col_name(colnum)}2:{col_name(colnum)}{ROWS}", "0"))
        if base_name in {"QuotedQuantity", "OrderQuantity", "AllocatedQuantityBase", "CanceledQuantityBase", "EstimatedQuantity", "RateToBase", "ExchangeRateToBase", "ExchangeRateToBaseSnapshot", "NetUnitPriceTransaction", "AmountTransaction", "LeadEstimateTransaction"}:
            validations.append(("decimalNonNegative", f"{col_name(colnum)}2:{col_name(colnum)}{ROWS}", "0"))
        if base_name == "Probability":
            validations.append(("decimalBetween", f"{col_name(colnum)}2:{col_name(colnum)}{ROWS}", "0"))
        if sheet_name == "CurrencyRules" and base_name == "MinorUnitPrecision":
            validations.append(("wholeBetween", f"{col_name(colnum)}2:{col_name(colnum)}{ROWS}", "0"))
    if not validations:
        return
    dvs = ET.SubElement(root, tag("dataValidations"), {"count": str(len(validations))})
    for typ, sqref, formula in validations:
        attrs = {"type": typ, "sqref": sqref, "allowBlank": "1", "showErrorMessage": "1"}
        if typ == "decimalPositive":
            attrs.update({"type": "decimal", "operator": "greaterThan"})
        elif typ == "decimalNonNegative":
            attrs.update({"type": "decimal", "operator": "greaterThanOrEqual"})
        elif typ == "decimalBetween":
            attrs.update({"type": "decimal", "operator": "between"})
        elif typ == "wholeBetween":
            attrs.update({"type": "whole", "operator": "between"})
        elif typ == "custom":
            attrs.update({"type": "custom", "errorStyle": "stop"})
        dv = ET.SubElement(dvs, tag("dataValidation"), attrs)
        ET.SubElement(dv, tag("formula1")).text = formula
        if typ in {"decimalPositive", "decimalNonNegative", "decimalBetween", "wholeBetween"}:
            ET.SubElement(dv, tag("formula2")).text = "4" if typ == "wholeBetween" else "1" if typ == "decimalBetween" else "0"


def worksheet_xml(name: str, config: dict, table_id: int) -> tuple[bytes, str | None]:
    root = ET.Element(tag("worksheet"))
    views = ET.SubElement(root, tag("sheetViews"))
    view = ET.SubElement(views, tag("sheetView"), {"workbookViewId": "0"})
    ET.SubElement(view, tag("pane"), {"ySplit": "1", "topLeftCell": "A2", "activePane": "bottomLeft", "state": "frozen"})
    ET.SubElement(root, tag("sheetFormatPr"), {"defaultRowHeight": "18"})
    data = ET.SubElement(root, tag("sheetData"))
    kind = config.get("kind", "table")
    if kind == "guide":
        for ridx, values in enumerate(config["rows"], 1):
            row = ET.SubElement(data, tag("row"), {"r": str(ridx)})
            for cidx, value in enumerate(values, 1):
                xml_cell(row, f"{col_name(cidx)}{ridx}", str(value), 1 if ridx == 1 else 0)
        return ET.tostring(root, encoding="utf-8", xml_declaration=True), None
    if kind == "forecast":
        rows = config["rows"]
        for ridx, values in enumerate(rows, 1):
            row = ET.SubElement(data, tag("row"), {"r": str(ridx)})
            for cidx, value in enumerate(values, 1):
                is_formula = isinstance(value, str) and value.startswith("=")
                style = 1 if ridx == 1 else formula_style("ValueBase") if is_formula and cidx == 3 else 3
                xml_cell(row, f"{col_name(cidx)}{ridx}", str(value), style, is_formula)
        return ET.tostring(root, encoding="utf-8", xml_declaration=True), None

    columns = config["columns"]
    row1 = ET.SubElement(data, tag("row"), {"r": "1"})
    for cidx, header in enumerate(columns, 1):
        xml_cell(row1, f"{col_name(cidx)}1", header, 1)
    if config.get("rows"):
        for ridx, values in enumerate(config["rows"], 2):
            row = ET.SubElement(data, tag("row"), {"r": str(ridx)})
            for cidx, value in enumerate(values, 1):
                field = config["columns"][cidx - 1].split(" [")[0]
                xml_input_cell(row, f"{col_name(cidx)}{ridx}", str(value), field, locked=name in APPEND_ONLY_SHEETS)
    else:
        for ridx in range(2, ROWS + 1):
            row = ET.SubElement(data, tag("row"), {"r": str(ridx)})
            for cidx, header in enumerate(columns, 1):
                field = header.split(" [")[0]
                formula = formula_for(name, field, ridx, columns) if "[DERIVED]" in header else None
                if formula:
                    xml_cell(row, f"{col_name(cidx)}{ridx}", formula, formula_style(field), True)
                else:
                    style = input_style(field, locked=name in APPEND_ONLY_SHEETS)
                    xml_cell(row, f"{col_name(cidx)}{ridx}", "", style)
    data_validations(root, name, columns)
    if kind in {"table", "forecast"}:
        protection = ET.Element(tag("sheetProtection"), {
            "sheet": "1",
            "objects": "1",
            "scenarios": "1",
            "selectLockedCells": "0",
            "selectUnlockedCells": "0",
        })
        following = next(
            (root.find(tag(item)) for item in ("dataValidations", "tableParts") if root.find(tag(item)) is not None),
            None,
        )
        root.insert(list(root).index(following) if following is not None else len(root), protection)
    end = f"{col_name(len(columns))}{ROWS if not config.get('rows') else len(config['rows']) + 1}"
    table_parts = ET.SubElement(root, tag("tableParts"), {"count": "1"})
    ET.SubElement(table_parts, tag("tablePart"), {f"{{{NS_REL_DOC}}}id": "rId1"})
    rels = ET.Element(f"{{{NS_REL_PKG}}}Relationships")
    ET.SubElement(rels, f"{{{NS_REL_PKG}}}Relationship", {
        "Id": "rId1",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table",
        "Target": f"../tables/table{table_id}.xml",
    })
    return ET.tostring(root, encoding="utf-8", xml_declaration=True), ET.tostring(rels, encoding="utf-8", xml_declaration=True).decode()


def table_xml(table_id: int, name: str, columns: list[str], rows: int = ROWS) -> bytes:
    root = ET.Element(tag("table"), {
        "id": str(table_id),
        "name": re.sub(r"[^A-Za-z0-9_]", "", name),
        "displayName": re.sub(r"[^A-Za-z0-9_]", "", name),
        "ref": f"A1:{col_name(len(columns))}{rows}",
        "totalsRowShown": "0",
    })
    ET.SubElement(root, tag("autoFilter"), {"ref": f"A1:{col_name(len(columns))}{rows}"})
    cols = ET.SubElement(root, tag("tableColumns"), {"count": str(len(columns))})
    for index, column in enumerate(columns, 1):
        ET.SubElement(cols, tag("tableColumn"), {"id": str(index), "name": column})
    ET.SubElement(root, tag("tableStyleInfo"), {
        "name": "TableStyleMedium2",
        "showFirstColumn": "0",
        "showLastColumn": "0",
        "showRowStripes": "1",
        "showColumnStripes": "0",
    })
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def styles_xml() -> bytes:
    root = ET.Element(tag("styleSheet"))
    numfmts = ET.SubElement(root, tag("numFmts"), {"count": "4"})
    ET.SubElement(numfmts, tag("numFmt"), {"numFmtId": "164", "formatCode": "#,##0.00;[Red]-#,##0.00;0.00"})
    ET.SubElement(numfmts, tag("numFmt"), {"numFmtId": "165", "formatCode": "yyyy-mm-dd hh:mm"})
    ET.SubElement(numfmts, tag("numFmt"), {"numFmtId": "166", "formatCode": "0%"})
    ET.SubElement(numfmts, tag("numFmt"), {"numFmtId": "167", "formatCode": "0"})
    fonts = ET.SubElement(root, tag("fonts"), {"count": "2"})
    ET.SubElement(fonts, tag("font"))
    font = ET.SubElement(fonts, tag("font"))
    ET.SubElement(font, tag("b"))
    ET.SubElement(font, tag("color"), {"rgb": "FFFFFFFF"})
    ET.SubElement(font, tag("sz"), {"val": "11"})
    fills = ET.SubElement(root, tag("fills"), {"count": "2"})
    ET.SubElement(fills, tag("fill"))
    fill = ET.SubElement(fills, tag("fill"))
    ET.SubElement(fill, tag("patternFill"), {"patternType": "solid"})
    ET.SubElement(fill[0], tag("fgColor"), {"rgb": "FF1F4E78"})
    ET.SubElement(fill[0], tag("bgColor"), {"indexed": "64"})
    borders = ET.SubElement(root, tag("borders"), {"count": "1"})
    ET.SubElement(borders, tag("border"))
    style_xfs = ET.SubElement(root, tag("cellStyleXfs"), {"count": "1"})
    ET.SubElement(style_xfs, tag("xf"), {"numFmtId": "0", "fontId": "0", "fillId": "0", "borderId": "0"})
    xfs = ET.SubElement(root, tag("cellXfs"), {"count": "13"})
    ET.SubElement(xfs, tag("xf"), {"numFmtId": "0", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0"})
    ET.SubElement(xfs, tag("xf"), {"numFmtId": "0", "fontId": "1", "fillId": "1", "borderId": "0", "xfId": "0", "applyFont": "1", "applyFill": "1"})
    ET.SubElement(xfs, tag("xf"), {"numFmtId": "0", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1"})
    editable_text = ET.SubElement(xfs, tag("xf"), {"numFmtId": "0", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyProtection": "1"})
    ET.SubElement(editable_text, tag("protection"), {"locked": "0"})
    editable_number = ET.SubElement(xfs, tag("xf"), {"numFmtId": "164", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1", "applyProtection": "1"})
    ET.SubElement(editable_number, tag("protection"), {"locked": "0"})
    editable_date = ET.SubElement(xfs, tag("xf"), {"numFmtId": "165", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1", "applyProtection": "1"})
    ET.SubElement(editable_date, tag("protection"), {"locked": "0"})
    editable_percent = ET.SubElement(xfs, tag("xf"), {"numFmtId": "166", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1", "applyProtection": "1"})
    ET.SubElement(editable_percent, tag("protection"), {"locked": "0"})
    ET.SubElement(xfs, tag("xf"), {"numFmtId": "164", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1"})
    ET.SubElement(xfs, tag("xf"), {"numFmtId": "164", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1"})
    ET.SubElement(xfs, tag("xf"), {"numFmtId": "165", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1"})
    ET.SubElement(xfs, tag("xf"), {"numFmtId": "166", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1"})
    editable_integer = ET.SubElement(xfs, tag("xf"), {"numFmtId": "167", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1", "applyProtection": "1"})
    ET.SubElement(editable_integer, tag("protection"), {"locked": "0"})
    ET.SubElement(xfs, tag("xf"), {"numFmtId": "167", "fontId": "0", "fillId": "0", "borderId": "0", "xfId": "0", "applyNumberFormat": "1"})
    cellstyles = ET.SubElement(root, tag("cellStyles"), {"count": "1"})
    ET.SubElement(cellstyles, tag("cellStyle"), {"name": "Normal", "xfId": "0", "builtinId": "0"})
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def workbook_xml(sheet_names: list[str]) -> tuple[bytes, bytes]:
    root = ET.Element(tag("workbook"))
    sheets = ET.SubElement(root, tag("sheets"))
    rels = ET.Element(f"{{{NS_REL_PKG}}}Relationships")
    for index, name in enumerate(sheet_names, 1):
        ET.SubElement(sheets, tag("sheet"), {
            "name": name,
            "sheetId": str(index),
            f"{{{NS_REL_DOC}}}id": f"rId{index}",
        })
        ET.SubElement(rels, f"{{{NS_REL_PKG}}}Relationship", {
            "Id": f"rId{index}",
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            "Target": f"worksheets/sheet{index}.xml",
        })
    defined_names = ET.SubElement(root, tag("definedNames"))
    id_columns = {
        "BuyerIDs": ("Buyers", "BuyerID"),
        "LeadIDs": ("Leads", "LeadID"),
        "ProductIDs": ("Products", "ProductID"),
        "ContactIDs": ("Contacts", "ContactID"),
        "QuotationSeriesIDs": ("QuotationSeries", "QuotationSeriesID"),
        "QuotationVersionIDs": ("QuotationVersions", "QuotationVersionID"),
        "QuotationSeriesLineIDs": ("AllocationPools", "QuotationSeriesLineID"),
        "OrderIDs": ("Orders", "OrderID"),
        "OrderLineIDs": ("OrderLines", "OrderLineID"),
        "QuotationVersionLineIDs": ("QuotationVersionLines", "QuotationVersionLineID"),
        "AcceptanceEventIDs": ("AcceptanceHistory", "AcceptanceEventID"),
        "ExchangeRateSnapshotIDs": ("ExchangeRateSnapshots", "ExchangeRateSnapshotID"),
    }
    for range_name, (sheet, field) in id_columns.items():
        column_number = column_index(SHEETS[sheet]["columns"], field)
        column = col_name(column_number)
        ET.SubElement(defined_names, tag("definedName"), {"name": range_name}).text = f"'{sheet}'!${column}$2:${column}${ROWS}"
    ET.SubElement(root, tag("calcPr"), {"calcMode": "auto", "fullCalcOnLoad": "1", "forceFullCalc": "1"})
    return (
        ET.tostring(root, encoding="utf-8", xml_declaration=True),
        ET.tostring(rels, encoding="utf-8", xml_declaration=True),
    )


def content_types(sheet_count: int, table_count: int) -> bytes:
    root = ET.Element(f"{{{NS_CT}}}Types")
    ET.SubElement(root, f"{{{NS_CT}}}Default", {"Extension": "rels", "ContentType": "application/vnd.openxmlformats-package.relationships+xml"})
    ET.SubElement(root, f"{{{NS_CT}}}Default", {"Extension": "xml", "ContentType": "application/xml"})
    ET.SubElement(root, f"{{{NS_CT}}}Override", {"PartName": "/xl/workbook.xml", "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"})
    ET.SubElement(root, f"{{{NS_CT}}}Override", {"PartName": "/xl/styles.xml", "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"})
    for i in range(1, sheet_count + 1):
        ET.SubElement(root, f"{{{NS_CT}}}Override", {"PartName": f"/xl/worksheets/sheet{i}.xml", "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"})
    for i in range(1, table_count + 1):
        ET.SubElement(root, f"{{{NS_CT}}}Override", {"PartName": f"/xl/tables/table{i}.xml", "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"})
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def main() -> None:
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    names = list(SHEETS)
    table_index = 0
    table_map: dict[str, int] = {}
    for name, config in SHEETS.items():
        if config.get("kind", "table") == "table":
            table_index += 1
            table_map[name] = table_index
    workbook_sheets = {}
    for name, config in SHEETS.items():
        if name == "DataDictionary":
            rows = []
            for table, table_config in SHEETS.items():
                for field in table_config.get("columns", []):
                    field_name = field.split(" [")[0]
                    data_class = "Derived formula" if "[DERIVED]" in field else "Historical event" if "Event" in field or "History" in table else "Snapshot" if "Snapshot" in field or "Factor" in field else "User-entered"
                    key_ref = "Primary key" if field_name.endswith("ID") and field_name in {"BuyerID", "LeadID", "ProductID", "ContactID", "ActivityID", "LeadProductInterestID", "QuotationSeriesID", "QuotationVersionID", "QuotationVersionLineID", "QuotationSeriesLineID", "AcceptanceEventID", "ExchangeRateSnapshotID", "UnitConversionSnapshotID", "QuoteChargeID", "QuoteLineChargeShareID", "OrderID", "OrderLineID", "AllocationID", "OrderChargeID", "CancellationEventID", "CancellationReversalID", "DecisionID"} else "Foreign key / reference" if field_name.endswith("ID") else ""
                    rule = "Unique immutable text ID" if key_ref == "Primary key" else "See V1 specification and user guide"
                    rows.append([table, field_name, f"{field_name} for {table}", data_class, key_ref, rule])
            workbook_sheets[name] = {**config, "rows": rows}
        elif name == "Decisions":
            rows = [
                ["DEC-001", "Materially different product/scope criteria", "", "Yes", "Business owner", "Pending", "", "", "Controls creation of a new allocation pool."],
                ["DEC-002", "Conversion factors may vary within a pool", "Per-line snapshot", "Yes", "Business owner", "Pending", "", "", "Pool line price/capacity valuation must remain deterministic."],
                ["DEC-003", "Currency minor-unit precision and rounding", "2 digits provisional only", "Yes", "Finance owner", "Pending", "", "", "Configure by currency before production."],
                ["DEC-004", "Cancellation authorization requirement", "Required provisionally", "Yes", "Business owner", "Pending", "", "", "Configurable approval process."],
                ["DEC-005", "Correction event authorization role", "Required; role pending", "Yes", "Business owner", "Pending", "", "", "Append-only corrections only."],
                ["DEC-006", "Approved fixed-charge exceptions", "None", "Yes", "Finance owner", "Pending", "", "", "No undocumented forecast exceptions."],
                ["DEC-007", "Workbook system-of-record status", "Single authoritative workbook provisional", "Yes", "CRM owner", "Pending", "", "", "Affects concurrency and recovery controls."],
            ]
            workbook_sheets[name] = {**config, "rows": rows}
        else:
            workbook_sheets[name] = config
    wb, wb_rels = workbook_xml(names)
    root_rels = ET.Element(f"{{{NS_REL_PKG}}}Relationships")
    ET.SubElement(root_rels, f"{{{NS_REL_PKG}}}Relationship", {
        "Id": "rId1",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        "Target": "xl/workbook.xml",
    })
    with ZipFile(OUTPUT, "w", ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types(len(names), table_index))
        archive.writestr("_rels/.rels", ET.tostring(root_rels, encoding="utf-8", xml_declaration=True))
        archive.writestr("xl/workbook.xml", wb)
        archive.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        archive.writestr("xl/styles.xml", styles_xml())
        for sheet_idx, name in enumerate(names, 1):
            config = workbook_sheets[name]
            data, rels = worksheet_xml(name, config, table_map.get(name, 0))
            archive.writestr(f"xl/worksheets/sheet{sheet_idx}.xml", data)
            if rels:
                archive.writestr(f"xl/worksheets/_rels/sheet{sheet_idx}.xml.rels", rels)
            if name in table_map:
                row_count = max(ROWS, len(config.get("rows", [])) + 1)
                archive.writestr(f"xl/tables/table{table_map[name]}.xml", table_xml(table_map[name], name, config["columns"], row_count))
    print(f"Created {OUTPUT.relative_to(ROOT)} ({OUTPUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
