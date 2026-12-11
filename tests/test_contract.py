from pathlib import Path

import yaml
from jsonschema import Draft202012Validator


def test_parse_result_matches_openapi(client, word_file):
    api = yaml.safe_load(Path("api/office-service.openapi.yaml").read_text(encoding="utf-8"))
    assert set(api["paths"]) == {
        "/v1/office/parse",
        "/v1/office/preview.pdf",
        "/health/live",
        "/health/ready",
    }
    schemas = api["components"]["schemas"]
    validator = Draft202012Validator(
        {"$ref": "#/schemas/ParseResult", "schemas": schemas, "components": api["components"]}
    )
    for name, payload in (("sample.docx", word_file), ("note.txt", b"text")):
        for suffix in ("", "?includeMarkdown=true"):
            result = client.post(f"/v1/office/parse{suffix}", files={"file": (name, payload)})
            assert result.status_code == 200
            validator.validate(result.json())
