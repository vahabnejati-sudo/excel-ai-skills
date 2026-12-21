"""P06 structured decision cases; not an autonomous agent or legal audit."""
import sys, unittest
from datetime import date
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from consulting_engine import consult,source_gate

class ConsultingEngineTests(unittest.TestCase):
    def request(self,**kwargs):
        return {"mode":"build","goal":"Create a workbook","domain":"production","fields":[],"settings":[],**kwargs}

    def test_production_missing_prerequisites(self):
        p=consult(self.request(fields=["input_mass","waste_mass"],food=True,jurisdiction="IR"))
        byid={x["id"]:x for x in p["recommendations"]}
        self.assertEqual(byid["waste"]["status"],"candidate_ready")
        self.assertEqual(byid["waste"]["definition"],"sum waste / sum input")
        self.assertIn("person_id",byid["labor_rate"]["missing_fields"])
        self.assertIn("closing_mass",byid["balance"]["missing_fields"])
        self.assertIn("food_safety",p["source_routes"])
        self.assertIn("iran_authority_if_applicable",p["source_routes"])
        self.assertTrue(all(x["threshold"] is None and not x["implementation_authorized"] for x in p["recommendations"]))
        self.assertFalse(p["automatic_dashboard"])
        self.assertFalse(p["release_authorized"])

    def test_routing_and_minimal_register(self):
        for mode,action in [("advice","teach exact steps"),("analysis","reconcile source records and report findings"),
                            ("build","build editable workbook"),("repair","preserve and audit original; save separate copy")]:
            p=consult(self.request(mode=mode,domain="register",minimal=True,fields=["record_id"]))
            self.assertEqual(p["action"],action)
            self.assertEqual([x["id"] for x in p["recommendations"]],["duplicates"])
            self.assertFalse(p["automatic_dashboard"])
        self.assertEqual(consult(self.request(domain="general"))["recommendations"],[])

    def test_industrial_routes_check_domain_specific_prerequisites(self):
        cases = [
            ("maintenance", "downtime", ["asset_id", "event_id", "start", "end", "stop_class"],
             ["report_period", "stop_classification"], "manufacturing"),
            ("procurement", "open_po", ["po_line_id", "item_id", "ordered_qty", "cancelled_qty", "accepted_received_qty", "unit"],
             ["receipt_and_cancellation_policy"], "procurement_policy"),
            ("logistics", "otif", ["commitment_id", "promised_at", "delivered_at", "committed_qty", "delivered_qty"],
             ["eligibility_definition", "on_time_rule", "in_full_rule"], "service_contract"),
            ("hse", "overdue_actions", ["action_id", "site_id", "due_date", "status"],
             ["as_of_date", "open_status_definition"], "occupational_safety"),
            ("utilities", "energy_intensity", ["period", "boundary_id", "energy_kwh", "eligible_output", "output_unit"],
             ["energy_boundary", "output_definition", "meter_reconciliation"], "energy_management"),
        ]
        for domain, metric, fields, settings, route in cases:
            with self.subTest(domain=domain):
                plan = consult(self.request(domain=domain, mode="analysis", fields=fields))
                item = next(candidate for candidate in plan["recommendations"] if candidate["id"] == metric)
                self.assertEqual(item["status"], "prerequisites_missing")
                self.assertEqual(item["missing_settings"], settings)
                self.assertIn(route, plan["source_routes"])
                self.assertFalse(plan["automatic_dashboard"])
                plan = consult(self.request(domain=domain, fields=fields, settings=settings))
                item = next(candidate for candidate in plan["recommendations"] if candidate["id"] == metric)
                self.assertEqual(item["status"], "candidate_ready")
                self.assertIsNone(item["threshold"])
                self.assertFalse(item["implementation_authorized"])

    def test_budget_and_project_settings(self):
        p=consult(self.request(domain="finance",fields=["date","actual_amount","category"],settings=["currency"]))
        byid={x["id"]:x for x in p["recommendations"]}
        self.assertEqual(byid["expenses"]["status"],"candidate_ready")
        self.assertEqual(byid["variance"]["missing_settings"],["budget"])
        p=consult(self.request(domain="project",fields=["task_id","due_date","status"]))
        self.assertIn("as_of_date",next(x for x in p["recommendations"] if x["id"]=="overdue")["missing_settings"])

    def test_original_non_catalogue_measure(self):
        custom=dict(id="reading",fa="پیشرفت مطالعه",en="Reading progress",fields=["pages_read","pages_total"],method="weighted_ratio",
            unit="fraction",aggregation="sum pages read / sum planned pages",display="table",benefit="Track study plan")
        p=consult(self.request(domain="general",mode="advice",language="en",custom=[custom],fields=["pages_read","pages_total"]))
        self.assertEqual(p["recommendations"][0]["label"],"Reading progress")
        self.assertEqual(p["recommendations"][0]["status"],"candidate_ready")
        with self.assertRaises(ValueError):consult(self.request(custom=[custom,custom]))

    def test_source_evidence(self):
        asof=date(2026,12,2)
        # Entirely fictional evidence; tests metadata gate, never actual authority.
        r=dict(publisher="Fixture authority",url="https://example.org/document",document_id="Fixture 1",edition="2026",access_date="2026-12-01",effective_date="2026-01-01",
               jurisdiction="Fixture",scope="Fixture scope",kind="contract",applicability="confirmed",access="overview",approved=True,binding=True)
        self.assertFalse(source_gate(r,as_of=asof)["threshold_ready"])
        good={**r,"access":"controlled_text"}
        self.assertTrue(source_gate(good,as_of=asof)["threshold_ready"])
        self.assertFalse(source_gate(good,as_of=asof)["authenticated_by_engine"])
        for patch in ({"approved":False},{"binding":False},{"kind":"guidance"},{"applicability":"unknown"},
                      {"effective_date":"2027-01-01"},{"access_date":"2027-01-01"},{"url":"http://example.org"},
                      {"edition":""},{"access":"unavailable"}):
            with self.subTest(patch=patch):
                self.assertFalse(source_gate({**good,**patch},as_of=asof)["threshold_ready"])

    def test_validation(self):
        for patch in ({"mode":"unknown"},{"domain":"unknown"},{"fields":["a","a"]},{"language":"xx"},{"regulated":"yes"},{"capabilities":["invented"]}):
            with self.subTest(patch=patch),self.assertRaises(ValueError):consult(self.request(**patch))

if __name__=="__main__":unittest.main()
