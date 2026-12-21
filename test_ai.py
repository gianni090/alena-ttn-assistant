import json
import io
import urllib.error
import unittest
from unittest.mock import patch
import groq
import httpx
from ai import PROVIDERS, parse_response, _response_format, check_connection, extract
from benchmark import FIELDS, CASES, score_case, run_benchmark


REAL_GROQ = groq.Groq


class TestAI(unittest.TestCase):
    def groq_transport(self, handler):
        # Exercise the actual SDK and its HTTP serialization without contacting
        # the provider, sending secrets or consuming live requests.
        def client(**kwargs):
            return REAL_GROQ(**kwargs, http_client=httpx.Client(
                transport=httpx.MockTransport(handler), trust_env=False))
        return patch("ai.groq.Groq", side_effect=client)

    def test_groq_connection_without_generation(self):
        provider = "Groq (бесплатный лимит)"
        requests = []
        def handler(request):
            requests.append(request)
            return httpx.Response(200, json={"object":"list", "data":[{"id":"openai/gpt-oss-20b", "active":True}]})
        with self.groq_transport(handler) as factory:
            ok, result = check_connection(provider, "dummy")
            self.assertTrue(ok)
            self.assertIn("HTTP 200", result)
            self.assertEqual(factory.call_args.kwargs["max_retries"], 0)
            self.assertEqual(len(requests), 1)
            request = requests[0]
            self.assertEqual(request.method, "GET")
            self.assertEqual(str(request.url), "https://api.groq.com/openai/v1/models")
            self.assertEqual(request.headers["Authorization"], "Bearer dummy")
            self.assertEqual(request.content, b"")

    def test_groq_model_not_available(self):
        with self.groq_transport(lambda req: httpx.Response(200, json={"object":"list", "data":[{"id":"openai/gpt-oss-20b","active":False}]})):
            ok, result = check_connection("Groq (бесплатный лимит)", "dummy")
        self.assertFalse(ok)
        self.assertIn("ключ принят", result)
        self.assertIn("отсутствует", result)

    def test_openrouter_key_check_without_generation(self):
        with patch("ai.urllib.request.urlopen", return_value=io.BytesIO(b'{"data":{"limit_remaining":1}}')) as urlopen:
            ok, result = check_connection("OpenRouter — GLM 5.3 (free)", "dummy")
            request = urlopen.call_args.args[0]
            self.assertTrue(ok)
            self.assertEqual(request.full_url, "https://openrouter.ai/api/v1/key")
            self.assertEqual(request.get_method(), "GET")
            self.assertIsNone(request.data)

    def test_safe_distinct_http_errors_in_check_and_extraction(self):
        provider = "Groq (бесплатный лимит)"
        for code, expected in [(401, "ключ не принят"), (403, "доступ запрещён"), (429, "Limits в Groq Console")]:
            with self.subTest(code=code):
                requests = []
                def handler(request):
                    requests.append(request)
                    return httpx.Response(code, json={"error":{"message":"sensitive-dummy", "type":"error"}})
                with self.groq_transport(handler):
                    ok, result = check_connection(provider, "dummy")
                    self.assertFalse(ok)
                    self.assertIn(f"HTTP {code}", result)
                    self.assertIn(expected, result)
                    self.assertNotIn("sensitive-dummy", result)
                    with self.assertRaises(RuntimeError) as caught:
                        extract(provider, "dummy", {"okpo":"ОКПО"}, {"1С":"ОКПО 12345678"})
                    self.assertEqual(str(caught.exception), result)
                self.assertEqual(len(requests), 2)

    def test_groq_html_error_is_safe(self):
        with self.groq_transport(lambda req: httpx.Response(403, text="<html>sensitive-dummy</html>", headers={"Content-Type":"text/html", "CF-Ray":"fedcba9876543210-ABC", "X-Request-ID":"dummy-secret"})):
            ok, result = check_connection("Groq (бесплатный лимит)", "dummy")
        self.assertFalse(ok)
        self.assertIn("HTML", result)
        self.assertIn("fedcba9876543210-ABC", result)
        self.assertNotIn("sensitive-dummy", result)
        self.assertNotIn("dummy-secret", result)

    def test_groq_extraction_with_real_sdk_transport(self):
        requests = []
        def handler(request):
            requests.append(request)
            return httpx.Response(200, json={"id":"mock", "object":"chat.completion", "created":0, "model":"openai/gpt-oss-20b", "choices":[{"index":0,"finish_reason":"stop","message":{"role":"assistant","content":json.dumps({"fields":{"okpo":{"value":"12345678","source":"1С","evidence":"ОКПО 12345678"}}})}}]})
        with self.groq_transport(handler):
            result = extract("Groq (бесплатный лимит)", "dummy", {"okpo":"ОКПО"}, {"1С":"ОКПО 12345678"})
        self.assertEqual(result["okpo"]["value"], "12345678")
        self.assertEqual(len(requests), 1)
        self.assertEqual(requests[0].method, "POST")
        self.assertEqual(str(requests[0].url), "https://api.groq.com/openai/v1/chat/completions")
        body = json.loads(requests[0].content)
        self.assertEqual(body["model"], "openai/gpt-oss-20b")
        self.assertEqual(body["response_format"], {"type":"json_object"})
        self.assertNotIn("dummy", requests[0].content.decode())

    def test_wrong_provider_and_invalid_token(self):
        with patch("ai.urllib.request.urlopen") as urlopen, patch("ai.groq.Groq") as groq_factory:
            for provider, key in [("Groq (бесплатный лимит)", "sk-or-dummy"), ("OpenRouter — GLM 5.3 (free)", "gsk_dummy"), ("Groq (бесплатный лимит)", "Bearer dummy"), ("Groq (бесплатный лимит)", "dummy\nkey")]:
                with self.subTest(provider=provider):
                    ok, result = check_connection(provider, key)
                    self.assertFalse(ok)
                    self.assertNotIn(key, result)
            urlopen.assert_not_called()
            groq_factory.assert_not_called()

    def test_unexpected_provider_response(self):
        with self.groq_transport(lambda req: httpx.Response(200, text="not JSON")):
            ok, result = check_connection("Groq (бесплатный лимит)", "dummy")
        self.assertFalse(ok)
        self.assertIn("Проверка не завершена", result)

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
