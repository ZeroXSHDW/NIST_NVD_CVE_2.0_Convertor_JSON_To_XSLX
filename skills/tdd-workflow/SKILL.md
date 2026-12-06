---
name: tdd-workflow
description: Test-driven development workflow for Python data processing projects
origin: ECC
---

# Test-Driven Development (TDD) Workflow

This skill provides a test-driven development methodology specifically for Python data processing projects like the NIST NVD CVE Convertor.

## When to Activate

- When starting a new feature or module in a data processing pipeline
- When refactoring existing code without breaking functionality
- Before making changes to critical data transformation logic
- When onboarding to a new project to understand the codebase patterns
- As part of code review to ensure test coverage requirements are met
- When fixing bugs to prevent regression

## Core Principles

### 1. Red-Green-Refactor Cycle

**RED:** Write a failing test that defines the expected behavior
**GREEN:** Write minimal code to make the test pass
**REFACTOR:** Improve code structure while tests still pass

### 2. Test Isolation

- Each test should test one specific behavior
- Mock external dependencies (API calls, file I/O, database connections)
- Use fixtures for common test data setup
- Keep tests independent and order-agnostic

### 3. Coverage Threshold

- Minimum 80% test coverage required
- Focus on critical paths: data validation, transformation, output generation
- Edge cases and error handling must be covered

### 4. Test Pyramid

```
        +-------------+
        |  E2E Tests  |  <-- Critical user flows
        +-------------+
        | Integration |
        +-------------+
        |   Unit      |  <-- Individual functions, utilities
        +-------------+
```

## Test Categories

### Unit Tests

Test individual functions and utilities in isolation.

```python
def test_extract_description_handles_malformed_data():
    """Test that extract_description handles missing or malformed JSON."""
    from json_to_xlsx import extract_description
    
    # Test with None
    assert extract_description(None) == ""
    
    # Test with empty list
    assert extract_description([]) == ""
    
    # Test with valid data
    result = extract_description([{"lang": "en", "value": "Test description"}])
    assert result == "Test description"
```

### Integration Tests

Test the interaction between components (JSON → XLSX pipeline).

```python
def test_json_to_xlsx_pipeline_roundtrip():
    """Test that JSON data can be converted to XLSX and validated."""
    from json_to_xlsx import convert_json_to_xlsx
    from validate_xlsx import validate_output
    
    # Arrange
    json_data = load_fixture("sample_cve.json")
    
    # Act
    xlsx_path = convert_json_to_xlsx(json_data)
    
    # Assert
    errors = validate_output(xlsx_path)
    assert len(errors) == 0, f"Validation errors: {errors}"
```

### Data Integrity Tests

Ensure output matches input source exactly.

```python
def test_data_integrity_preservation():
    """Test that all CVE fields are preserved through conversion."""
    from validate_xlsx import check_data_integrity
    
    errors = check_data_integrity()
    assert errors.passed, f"Data integrity check failed: {errors.message}"
```

## Anti-Patterns (What NOT to Do)

### ❌ Testing Implementation Details

```python
# DON'T: Test private functions or internal implementation
def test_bad():
    source = "some data"
    # Testing private function _process_data
    result = _process_data(source)  # Avoid this!
    assert result == "expected"
```

### ❌ Skipping the RED Phase

```python
# DON'T: Write code first, then add a test that barely passes
def test_bad():
    write_code()  # Already written
    # Test that just happens to work with the existing code
    assert True  # Not a real test
```

### ❌ Testing Too Many Things at Once

```python
# DON'T: One test that covers the entire pipeline
def test_bad():
    # Tests JSON loading, parsing, transformation, AND XLSX output
    result = full_pipeline_test()
    assert result.is_valid()
    assert result.has_correct_columns()
    assert result.no_duplicates()
    assert result.coverage_is_80_percent()
```

### ❌ Hardcoding Values in Tests

```python
# DON'T: Make tests brittle by hardcoding
def test_bad():
    # Test fails if any CVE ID changes
    assert result.cve_ids == ["CVE-2024-1234", "CVE-2024-5678"]
```

### ❌ No Assertion or Meaningless Assertion

```python
# DON'T: Tests without proper assertions
def test_bad():
    some_function()  # What should happen?
    pass  # No verification
```

## Best Practices

### ✅ Do Write Tests Before Code

```python
# DO: Write the test first (RED phase)
def test_new_feature():
    result = new_feature(input_data)
    assert result == expected_output

# THEN: Write minimal code to pass (GREEN phase)
def new_feature(input_data):
    # Implementation
    return processed_result

# REFACTOR: Improve structure (REFACTOR phase)
def new_feature(input_data):
    # Clean, well-structured implementation
    return processed_result
```

### ✅ Do Use Fixtures for Test Data

```python
import pytest

@pytest.fixture
def sample_cve_data():
    """Provide sample CVE data for tests."""
    return {
        "cve": {
            "CVE_data_meta": {
                "ID": "CVE-2024-1234",
                "ASSIGNER": "mitre.org"
            },
            "description": {
                "description_data": [
                    {
                        "lang": "en",
                        "value": "Test vulnerability description"
                    }
                ]
            },
            "impact": {
                "base_metrics": {
                    "cvss": {
                        "version": "3.1",
                        "vectorString": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:L",
                        "baseScore": 7.5
                    }
                }
            }
        }
    }
```

### ✅ Do Mock External Dependencies

```python
from unittest.mock import patch, MagicMock

def test_with_mocked_network():
    """Test network-dependent code without actual network calls."""
    with patch('download_nvd.requests.get') as mock_get:
        mock_response = MagicMock()
        mock_response.status_code = 200
        mock_response.text = '<feed>test</feed>'
        mock_get.return_value = mock_response
        
        result = download_nvd_latest()
        assert result is not None
```

### ✅ Do Test Edge Cases

```python
def test_edge_cases():
    """Test various edge cases and error conditions."""
    # Empty input
    assert handle_empty() == []
    
    # None input
    assert handle_none() == ""
    
    # Malformed JSON
    assert handle_malformed(json.loads("not valid")) == ""
    
    # Missing optional fields
    assert handle_missing_fields({"id": "CVE-123"}) != None
```

### ✅ Do Keep Tests Independent

```python
# ✅ Good: Each test sets up its own data
def test_independent():
    data = create_test_data()
    result = process(data)
    assert result == expected

def test_another_independent():
    data = create_different_test_data()  # Fresh data
    result = process(data)
    assert result == expected2
```

### ✅ Do Use Descriptive Test Names

```python
# ✅ Good: Clear what is being tested
def test_extract_description_with_english():
    ...

def test_extract_description_with_malformed_data():
    ...

def test_extract_description_handles_none():
    ...
```

## Code Examples

### Example 1: Testing a Data Extraction Function

```python
# File: tests/test_extract.py
from extract import extract_english_description

def test_extract_english_description_basic():
    """Extract English description from CVE entry."""
    cve_entry = {
        "descriptions": [
            {"lang": "en", "value": "Buffer overflow in application"},
            {"lang": "fr", "value": "Dépassement de tampon"}
        ]
    }
    result = extract_english_description(cve_entry)
    assert result == "Buffer overflow in application"

def test_extract_english_description_no_english():
    """Fall back when no English description available."""
    cve_entry = {
        "descriptions": [
            {"lang": "fr", "value": "Dépassement de tampon"}
        ]
    }
    result = extract_english_description(cve_entry)
    assert result == "Dépassement de tampon"  # Falls back to first available

def test_extract_english_description_missing():
    """Handle missing descriptions gracefully."""
    cve_entry = {}
    result = extract_english_description(cve_entry)
    assert result == ""

def test_extract_english_description_malformed():
    """Handle malformed or None input."""
    result = extract_english_description(None)
    assert result == ""
```

### Example 2: Testing the Conversion Pipeline

```python
# File: tests/test_integration.py
import pytest
from json_to_xlsx import convert_json_to_xlsx
from validate_xlsx import check_data_integrity, check_column_structure
import tempfile
import os

def test_full_conversion_pipeline():
    """Test the complete JSON to XLSX conversion pipeline."""
    # Load sample fixture
    json_data = load_test_fixture("sample_cve.json")
    
    # Convert to XLSX
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        xlsx_path = tmp.name
    
    try:
        convert_json_to_xlsx(json_data, xlsx_path)
        
        # Validate output
        integrity_result = check_data_integrity(xlsx_path)
        assert integrity_result.passed, f"Data integrity failed: {integrity_result.message}"
        
        column_result = check_column_structure(xlsx_path)
        assert column_result.passed, f"Column structure failed: {column_result.message}"
        
    finally:
        os.unlink(xlsx_path)
```

### Example 3: Testing with Coverage

```python
# Run with coverage: pytest --cov=json_to_xlsx,utils,validate_xlsx --cov-report=term-missing
# Ensure 80%+ coverage is maintained

def test_with_coverage():
    """This test helps maintain coverage thresholds."""
    assert True  # Coverage is tracked separately
```

## Checklist: TDD Workflow for This Project

### Before Writing Code

- [ ] I have a clear understanding of the feature/bug requirement
- [ ] I know which functions/methods will be affected
- [ ] I've identified the edge cases and error conditions

### Writing Tests (RED Phase)

- [ ] I've written a test that fails before I write any code
- [ ] The test is specific and focuses on one behavior
- [ ] External dependencies are mocked
- [ ] Test data is self-contained (fixtures)

### Writing Code (GREEN Phase)

- [ ] I've written minimal code to make the test pass
- [ ] I've not over-engineered the solution
- [ ] The code follows existing project patterns

### Refactoring (REFACTOR Phase)

- [ ] All tests still pass after refactoring
- [ ] Code readability improved
- [ ] No duplicate test logic
- [ ] Coverage remains ≥80%

### Running Tests

- [ ] `pytest` runs successfully
- [ ] Coverage report shows ≥80% overall
- [ ] No new failures introduced
- [ ] Edge cases are covered

### Common Commands

```bash
# Run all tests with coverage
pytest --cov=json_to_xlsx,utils,validate_xlsx --cov-report=term-missing

# Run specific test file
pytest tests/test_extract.py -v

# Run with verbose output
pytest -v

# Check coverage threshold
pytest --cov --cov-report=json && python -c "import json; d=json.load(open('coverage.json')); print(d['totals']['percent_covered'], '%')"
```

## Related Skills

- `delivery-gate` - Quality gate for production releases (ensures TDD compliance)
- `security-scan` - Security analysis that benefits from TDD-tested code
- `python-patterns` - Python idioms and patterns for testable code