"""End-to-end test: inspect + generate using the sample template and JSON."""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from resume_builder import extract_template_keys, generate_resume_bytes, TemplateError

ROOT = Path(__file__).parent
template_path = ROOT / "sample_template.docx"
json_path = ROOT / "sample_data.json"

print("=" * 60)
print("TEST 1: extract_template_keys")
print("=" * 60)
template_bytes = template_path.read_bytes()
keys = extract_template_keys(template_bytes)
print(f"Found keys: {sorted(keys)}")
expected = {"SUMMARY", "ACME_BULLETS", "ACME_ENV", "GLOBEX_BULLETS", "GLOBEX_ENV"}
missing = expected - keys
extra = keys - expected
assert not missing, f"Missing expected keys: {missing}"
assert not extra, f"Found unexpected keys: {extra}"
print("✓ All expected keys found, no extras (loop vars correctly excluded)")

print()
print("=" * 60)
print("TEST 2: generate_resume_bytes (happy path)")
print("=" * 60)
data = json.loads(json_path.read_text())
out_bytes = generate_resume_bytes(data, template_bytes)
print(f"Generated {len(out_bytes)} bytes")

# Save and verify the output is a valid docx
out_path = ROOT / "test_output.docx"
out_path.write_bytes(out_bytes)
from docx import Document
verify_doc = Document(str(out_path))
text = "\n".join(p.text for p in verify_doc.paragraphs)
print("--- output preview ---")
print(text[:800])
print("--- end preview ---")
assert "Jane Doe" in text
assert "Senior Software Engineer" in text  # bold rendered as text
assert "Python, FastAPI, Kafka" in text
assert "{% for" not in text, "Jinja tags should be removed after rendering"
assert "{{" not in text, "Jinja tags should be removed after rendering"
print("✓ Resume rendered correctly, all bullets and env populated")

print()
print("=" * 60)
print("TEST 3: missing key in JSON should yield TemplateError (4xx, not 5xx)")
print("=" * 60)
incomplete = {"SUMMARY": ["only summary"], "ACME_BULLETS": ["x"], "ACME_ENV": "y"}
# Missing GLOBEX_BULLETS and GLOBEX_ENV
try:
    generate_resume_bytes(incomplete, template_bytes)
    print("✗ Expected TemplateError but got none")
    sys.exit(1)
except TemplateError as e:
    print(f"✓ TemplateError raised: {e}")
except Exception as e:
    print(f"✗ Wrong exception type: {type(e).__name__}: {e}")
    sys.exit(1)

print()
print("=" * 60)
print("TEST 4: invalid (non-zip) bytes should yield TemplateError")
print("=" * 60)
try:
    extract_template_keys(b"not a real docx")
    print("✗ Expected TemplateError but got none")
    sys.exit(1)
except TemplateError as e:
    print(f"✓ TemplateError raised: {e}")

print()
print("All tests passed.")
