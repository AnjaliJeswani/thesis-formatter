"""
Automated Test Suite for Thesis Formatter
-----------------------------------------
Validates:
1. Document audit accuracy on default and custom rules.
2. Configurable Auto-fix functionality ensuring 100% compliance.
3. Multiple presets (Generic Thesis, APA, IEEE, and Custom settings).
4. In-memory roundtrip without writing files to disk.
"""

import io
import sys
from docx import Document
from docx.shared import Inches, Pt
from thesis_formatter import (
    audit_document,
    auto_fix_document,
    create_sample_thesis_document,
    save_doc_to_bytes,
    DEFAULT_RULES,
    PRESET_CONFIGS,
)


def test_default_rules():
    print("\n--- Testing Default Generic Thesis Rules ---")
    sample_bytes = create_sample_thesis_document()
    doc_initial = Document(io.BytesIO(sample_bytes))

    # Audit initial non-compliant document
    initial_audit = audit_document(doc_initial, rules=DEFAULT_RULES)
    print(f"  -> Detected {initial_audit['total_issues']} issues on non-compliant sample.")
    assert initial_audit["total_issues"] > 0, "Expected issues to be detected"

    # Auto fix
    fixed_doc, metrics = auto_fix_document(doc_initial, rules=DEFAULT_RULES)
    fixed_bytes = save_doc_to_bytes(fixed_doc)

    # Re-audit
    reloaded = Document(io.BytesIO(fixed_bytes))
    post_audit = audit_document(reloaded, rules=DEFAULT_RULES)
    print(f"  -> Post-fix remaining issues: {post_audit['total_issues']}")
    assert post_audit["total_issues"] == 0, f"Expected 0 issues, got {post_audit['total_issues']}"
    print("  -> Default rules verified 100% compliant!")


def test_custom_rules():
    print("\n--- Testing Custom User Preferences ---")
    # Custom rules: Arial 11pt, 2.0 spacing, 1.2in margin, Heading 1 18pt Bold, No footer requirement
    custom_rules = {
        "font_name": "Arial",
        "font_size": 11.0,
        "line_spacing": 2.0,
        "margin_inches": 1.2,
        "h1_size": 18.0,
        "h1_bold": True,
        "require_page_numbers": False,
    }

    sample_bytes = create_sample_thesis_document()
    doc_initial = Document(io.BytesIO(sample_bytes))

    # Auto fix to custom rules
    fixed_doc, metrics = auto_fix_document(doc_initial, rules=custom_rules)
    fixed_bytes = save_doc_to_bytes(fixed_doc)

    # Re-audit against custom rules
    reloaded = Document(io.BytesIO(fixed_bytes))
    post_audit = audit_document(reloaded, rules=custom_rules)
    print(f"  -> Custom rules post-fix remaining issues: {post_audit['total_issues']}")
    assert post_audit["total_issues"] == 0, f"Expected 0 issues, got {post_audit['total_issues']}"
    print("  -> Custom preferences verified 100% compliant!")


def test_apa_and_ieee_presets():
    print("\n--- Testing Presets (APA & IEEE) ---")
    for preset_name, config in PRESET_CONFIGS.items():
        rules = {
            "font_name": config["font_name_choice"],
            "font_size": config["font_size"],
            "line_spacing": config["spacing_choice"],
            "margin_inches": config["margin_inches"],
            "h1_size": config["h1_size"],
            "h1_bold": config["h1_bold"],
            "require_page_numbers": config["require_page_numbers"],
        }
        
        doc = Document(io.BytesIO(create_sample_thesis_document()))
        fixed_doc, _ = auto_fix_document(doc, rules=rules)
        reloaded = Document(io.BytesIO(save_doc_to_bytes(fixed_doc)))
        audit = audit_document(reloaded, rules=rules)
        print(f"  -> Preset '{preset_name}' post-fix issues: {audit['total_issues']}")
        assert audit["total_issues"] == 0, f"Preset {preset_name} failed with {audit['total_issues']} issues"

    print("  -> All presets verified 100% compliant!")


def run_all_tests():
    print("=" * 60)
    print("Running Enhanced Thesis Formatter Test Suite...")
    print("=" * 60)
    test_default_rules()
    test_custom_rules()
    test_apa_and_ieee_presets()
    print("=" * 60)
    print("ALL TESTS PASSED SUCCESSFULLY! (100% compliant)")
    print("=" * 60)


if __name__ == "__main__":
    run_all_tests()
