"""Build one Sheets batch per workbook, after checking every vehicle tab."""
import calendar
from datetime import date

ST = "1b2sD5fOrDdfGGa-8-M0PEBUg5ZSXFzhxF1Oj2-R6FVU"
COMMON = "1Fu08Gou2DB4YmZi1Z4pXKON8GCVUlsdG"
TEST_FILES = dict.fromkeys(("UP80JT4509", "UP80JT7912", "UP79AT9051"), ST)
TEST_FILES["UP80GT6593"] = COMMON


def configure(drivers, mode, env):
    if mode not in ("test", "live"):
        raise ValueError("BILLING_MODE must be test or live")
    if mode == "test":
        for car, info in drivers.items():
            key = "TEST_COMMON_ID" if car == "UP80GT6593" else "TEST_ST_ID"
            info["file_id"] = env.get(key, TEST_FILES[car])


def cell(value):
    kind = "stringValue" if isinstance(value, str) else "numberValue"
    return {"userEnteredValue": {kind: value}}


def reset_requests(tab, year, month, title):
    sid = tab["properties"]["sheetId"]
    # Read C36:C39. A missing or damaged footer must never trigger a blind clear.
    rows = tab.get("data", [{}])[0].get("rowData", [])
    totals = [28 + i for i, row in enumerate(rows)
              if row.get("values") and row["values"][0].get("formattedValue", "")
              .strip().rstrip(":").upper() == "TOTAL"]
    if len(totals) != 1:
        raise ValueError(f"Check TOTAL in C36:C39 on {tab['properties']['title']}")
    old = totals[0]
    days = calendar.monthrange(year, month)[1]
    requests = []
    if old != days:
        # Keep the last day inside SUM ranges so Sheets adjusts references.
        span = dict(sheetId=sid, dimension="ROWS", startIndex=6 + min(old, days),
                    endIndex=6 + max(old, days))
        if days > old:
            requests.append({"insertDimension": {"range": span, "inheritFromBefore": True}})
        else:
            requests.append({"deleteDimension": {"range": span}})

    def update(index, data, fields):
        requests.append({"updateCells": {
            "start": {"sheetId": sid, "rowIndex": index, "columnIndex": 0},
            "rows": [{"values": values} for values in data], "fields": fields}})

    update(2, [[cell(title)]], "userEnteredValue")
    daily = []
    for day in range(1, days + 1):
        current = date(year, month, day)
        rgb = {"red": 1, "green": 0.95, "blue": 0.8} if current.weekday() == 6 else dict(red=1, green=1, blue=1)
        values = [cell(day), cell((current - date(1899, 12, 30)).days),
                  {}, {}, {}, {}, {}, {}, cell("No Movement")]
        for value in values:
            value["userEnteredFormat"] = {"backgroundColorStyle": {"rgbColor": rgb}}
        daily.append(values)
    update(7, daily, "userEnteredValue,userEnteredFormat.backgroundColorStyle")
    requests.append({"repeatCell": {
        "range": dict(sheetId=sid, startRowIndex=7, endRowIndex=7+days,
                      startColumnIndex=1, endColumnIndex=2),
        "cell": {"userEnteredFormat": {"numberFormat": {"type": "DATE", "pattern": "dd-mmm-yy"}}},
        "fields": "userEnteredFormat.numberFormat"}})
    return requests


def reset_all(api, drivers, year, month, title):
    groups = {}
    for info in drivers.values():
        groups.setdefault(info["file_id"], []).append(info["sheet"])
    plans = {}
    for file_id, names in groups.items():
        try:
            result = api.get(spreadsheetId=file_id,
                             ranges=[f"'{name}'!C36:C39" for name in names],
                             fields="sheets(properties(sheetId,title),data(rowData(values(formattedValue))))").execute()
        except Exception as exc:
            raise ValueError(f"Cannot read {', '.join(names)}. Check sharing and native Google Sheets format.") from exc
        tabs = {tab["properties"]["title"]: tab for tab in result["sheets"]}
        plans[file_id] = [req for name in names for req in reset_requests(tabs[name], year, month, title)]
    done = []
    for file_id, requests in plans.items():
        try:
            api.batchUpdate(spreadsheetId=file_id, body={"requests": requests}).execute()
        except Exception as exc:
            raise RuntimeError(f"Check {', '.join(groups[file_id])} before retrying. "
                               f"Confirmed resets: {', '.join(done) or 'none'}.") from exc
        done.extend(groups[file_id])
