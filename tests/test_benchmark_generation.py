"""P08-B1 benchmark oracle, smoke build and validation."""
import sys,tempfile,unittest
from pathlib import Path
from decimal import Decimal
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from benchmark_generation import fixture,worker,verify_cache

class GenerationBenchmarkTests(unittest.TestCase):
    def test_cycle_and_remainder(self):
        for family in ("bespoke","pair"):
            req,e=fixture(family,5)
            self.assertEqual(len(req["demo_rows"]),5)
            self.assertEqual(e["numerator"],60)
            self.assertEqual(e["denominator"],190)
            self.assertEqual(Decimal(e["ratio"]),Decimal(60)/190)
            self.assertEqual(len({r[0] for r in req["demo_rows"]}),5)
        for family,n in (("unknown",1),("pair",0),("bespoke",50001),("pair",True)):
            with self.assertRaises(ValueError):fixture(family,n)
    def test_smoke_and_oracle_failure(self):
        with tempfile.TemporaryDirectory() as d:
            for family in ("bespoke","pair"):
                p=Path(d)/(family+".xlsx")
                r=worker(family,17,p)
                self.assertEqual(r["cache_arithmetic"],"PASS")
                self.assertEqual(r["structure"],"PASS")
                self.assertEqual(r["excel_recalculation"],"NOT RUN")
                self.assertGreater(r["bytes"],0)
                self.assertGreater(r["formula_count"],0)
                wrong={**r["expected"],"numerator":-1}
                with self.assertRaises(ValueError):verify_cache(p,family,wrong)
if __name__=="__main__":unittest.main()
