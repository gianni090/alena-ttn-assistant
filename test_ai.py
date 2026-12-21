import json
import unittest
from ai import PROVIDERS, parse_response, _response_format
from benchmark import FIELDS, CASES, score_case, run_benchmark


class TestAI(unittest.TestCase):
    def test_exact_grounding_and_unknown(self):
        raw = json.dumps({"fields": {
            "okpo": {"value":"12345678","source":"1С","evidence":"ОКПО 12345678"},
            "person": {"value":"Выдуманный Ф.И.","source":"1С","evidence":"ОКПО 12345678"},
            "organization":{"value":"ООО Образец","source":"1С","evidence":"ООО Образец"},
            "document_number":None,
        }})
        actual = parse_response(raw, set(FIELDS), {"1С":"ОКПО 12345678; ООО Образец"})
        self.assertEqual(list(actual), ["okpo"])

    def test_strict_schema(self):
        schema = _response_format("z-ai/glm-5.3:free",FIELDS)["json_schema"]["schema"]
        self.assertEqual(set(schema["properties"]["fields"]["required"]),set(FIELDS))

    def test_only_free_openrouter(self):
        self.assertTrue(all(model.endswith(":free") or model=="openrouter/free" for name,(_,model) in PROVIDERS.items() if name.startswith("OpenRouter")))

    def test_perfect_benchmark(self):
        def fake(provider, key, fields, sources):
            case = next(c for c in CASES if c["sources"]==sources)
            return {k:{"value":v} for k,v in case["expected"].items()}
        rows = run_benchmark("test","dummy",callback=fake)
        self.assertEqual(sum(r["Верно"] for r in rows),12)
        self.assertEqual(sum(r["Ошибочно"] for r in rows),0)
        self.assertEqual(len(rows),3)

    def test_wrong_and_missing(self):
        result = score_case({"okpo":"12345678"},{"okpo":{"value":"87654321"},"person":{"value":"Wrong"}})
        self.assertEqual(result["Верно"],0)
        self.assertEqual(result["Ошибочно"],2)
        result = score_case({"okpo":"12345678"},{})
        self.assertEqual(result["Пропущено"],1)

    def test_benchmark_stops_on_error(self):
        def fake(*args):
            raise RuntimeError("Unavailable")
        rows=run_benchmark("test","dummy",callback=fake)
        self.assertEqual(len(rows),1)
        self.assertIn("Сбой",rows[0]["Статус"])

if __name__=="__main__":
    unittest.main()
