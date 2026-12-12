import calendar
import os
import unittest
from datetime import date
from unittest.mock import MagicMock, patch

from billing import reset_requests

def tab(name, days):
    return {"properties": {"title": name, "sheetId": 0},
            "data": [{"rowData": [{}]*(days-28)+[{"values": [{"formattedValue":"TOTAL:"}]}]}]}


class BillingTests(unittest.TestCase):
    def test_calendar(self):
        for old in range(28,32):
            for y,m in [(2027,2),(2028,2),(2026,11),(2026,12)]:
                n = calendar.monthrange(y,m)[1]
                plan = reset_requests(tab("car",old), y,m,"title")
                if old != n:
                    change = plan[0]["insertDimension" if n>old else "deleteDimension"]["range"]
                    self.assertEqual(change["endIndex"]-change["startIndex"],abs(n-old))
                    self.assertLess(change["endIndex"],7+max(n,old))
                rows = plan[-2]["updateCells"]["rows"]
                self.assertEqual(len(rows),n)
                for d,row in enumerate(rows,1):
                    cells = row["values"]
                    self.assertEqual(cells[8]["userEnteredValue"]["stringValue"],"No Movement")
                    self.assertFalse(any("userEnteredValue" in c for c in cells[2:8]))
                    for c in cells:
                        rgb = c["userEnteredFormat"]["backgroundColorStyle"]["rgbColor"]
                        self.assertEqual(rgb, dict(red=1, green=1, blue=0 if date(y,m,d).weekday()==6 else 1))

    def test_routes(self):
        mock = MagicMock()
        with patch.dict(os.environ, GOOGLE_SERVICE_ACCOUNT_JSON="{}",
                        MONGO_URI=""), \
             patch("google.oauth2.service_account.Credentials.from_service_account_info"), \
             patch("googleapiclient.discovery.build", return_value=mock):
            import app
        api = mock.spreadsheets.return_value
        client = app.app.test_client()
        form = dict(action="reset",code=app.ADMIN_CODE,month=12,year=2026)
        names = ["UP80JT4509", "UP80JT7912", "UP79AT9051"]
        ST = app.DRIVERS[names[0]]["file_id"]
        COMMON = app.DRIVERS["UP80GT6593"]["file_id"]
        self.assertNotEqual(ST, COMMON)
        self.assertTrue(all(app.DRIVERS[k]["file_id"] == ST for k in names))
        st = {"sheets":[tab(k,30) for k in names]}
        common = {"sheets":[tab("UP80GT6593",30)]}
        api.get.return_value.execute.side_effect = [st,{"sheets":[dict(tab("UP80GT6593",30),data=[{}])]},st,common]
        client.post("/admin", data=form)
        api.batchUpdate.assert_not_called()
        response = client.post("/admin", data=form)
        self.assertIn(b"All sheets updated",response.data)
        self.assertEqual([(c.kwargs["spreadsheetId"],len(c.kwargs["body"]["requests"]))
                          for c in api.batchUpdate.call_args_list],[(ST,12),(COMMON,4)])
        with client.session_transaction() as session:
            session["car"]="UP80GT6593"
        data=dict(entry_date="2026-12-31",opening=10,closing=20,start="09:00",end="18:00")
        values = api.values.return_value
        values.get.return_value.execute.return_value = {}
        client.post("/entry",data=data)
        values.update.assert_not_called()
        values.get.return_value.execute.return_value = {"values":[[(date(2026,12,31)-date(1899,12,30)).days]]}
        client.post("/entry",data=data)
        self.assertEqual(values.update.call_args.kwargs["body"]["values"][0][-1],"")
