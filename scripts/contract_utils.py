#!/usr/bin/env python3
"""Small, dependency-free helpers for the case output contract.

Supports the direct field mapping used by examples and the common JSON Schema
subset used by runtime contracts. It intentionally rejects unsupported schema
features during complete validation instead of silently ignoring them.
"""

from __future__ import annotations

from copy import deepcopy
import json
import re
from typing import Any


GENERIC_DEFAULTS = {
    "status": "in_progress",
    "presentation": "",
    "pdf": "",
    "previews": [],
    "evidence_map": "",
    "sources": [],
    "uncertainty": [],
    "changes": [],
    "artifacts": {},
}


def is_json_schema(contract: Any) -> bool:
    return isinstance(contract, dict) and (
        contract.get("type") == "object"
        or "properties" in contract
        or "required" in contract
        or "$schema" in contract
    ) and "fields" not in contract


def fields(contract: Any) -> dict[str, Any]:
    if not isinstance(contract, dict):
        return {}
    if isinstance(contract.get("fields"), dict):
        return contract["fields"]
    if isinstance(contract.get("properties"), dict):
        return contract["properties"]
    if is_json_schema(contract):
        return {}
    return contract


def allows_extra(contract: Any, key: str) -> bool:
    if not is_json_schema(contract):
        return True
    if key in fields(contract):
        return True
    return contract.get("additionalProperties", True) is not False


def placeholder(spec: Any) -> Any:
    if isinstance(spec, dict):
        if "default" in spec:
            return deepcopy(spec["default"])
        if "const" in spec:
            return deepcopy(spec["const"])
        if "enum" in spec:
            return None
        schema_type = spec.get("type")
        if isinstance(schema_type, list):
            schema_type = next((item for item in schema_type if item != "null"), "null")
        if schema_type == "array":
            return []
        if schema_type == "object":
            return {key: placeholder(value) for key, value in fields(spec).items()}
        if schema_type in {"number", "integer", "null"}:
            return None
        if schema_type == "boolean":
            return False
        if schema_type == "string":
            return ""
        if any(key in spec for key in ["anyOf", "oneOf", "allOf", "$ref"]):
            return None
        return {key: placeholder(value) for key, value in spec.items()}
    if isinstance(spec, list):
        return []
    if isinstance(spec, str):
        normalized = spec.strip().lower()
        if normalized in {"array", "list", "string[]", "object[]"}:
            return []
        if normalized in {"object", "dict", "map"}:
            return {}
        if normalized in {"number", "integer", "float", "null"}:
            return None
        if normalized in {"boolean", "bool"}:
            return False
        return ""
    if isinstance(spec, bool):
        return False
    if isinstance(spec, (int, float)):
        return None
    return None


def initial_result(contract: Any, case_id: str) -> dict[str, Any]:
    result = {key: placeholder(spec) for key, spec in fields(contract).items()}
    if allows_extra(contract, "case_id") or "case_id" in result:
        result["case_id"] = case_id
    for key, value in GENERIC_DEFAULTS.items():
        if key not in result and allows_extra(contract, key):
            result[key] = deepcopy(value)
    if "status" in result and not result["status"]:
        spec = fields(contract).get("status")
        enum = spec.get("enum", []) if isinstance(spec, dict) else []
        result["status"] = next((value for value in ["in_progress", "partial", "pending"] if value in enum), enum[0] if enum else "in_progress")
    return result


def resolve_ref(schema: Any, root: dict[str, Any]) -> Any:
    if not isinstance(schema, dict) or "$ref" not in schema:
        return schema
    ref = schema["$ref"]
    if not isinstance(ref, str) or not ref.startswith("#/"):
        raise ValueError(f"Only local JSON Schema $ref is supported: {ref}")
    value: Any = root
    for raw_part in ref[2:].split("/"):
        part = raw_part.replace("~1", "/").replace("~0", "~")
        if not isinstance(value, dict) or part not in value:
            raise ValueError(f"Unresolved JSON Schema reference: {ref}")
        value = value[part]
    return value


def type_matches(value: Any, schema_type: str) -> bool:
    return {
        "object": lambda: isinstance(value, dict),
        "array": lambda: isinstance(value, list),
        "string": lambda: isinstance(value, str),
        "number": lambda: isinstance(value, (int, float)) and not isinstance(value, bool),
        "integer": lambda: isinstance(value, int) and not isinstance(value, bool),
        "boolean": lambda: isinstance(value, bool),
        "null": lambda: value is None,
    }.get(schema_type, lambda: True)()


def validate(value: Any, schema: Any, root: dict[str, Any], path: str = "$", strict_content: bool = False) -> list[str]:
    """Validate a useful JSON Schema subset; direct field types are normalized."""
    if not isinstance(schema, dict):
        if isinstance(schema, str):
            schema = {"type": {"array": "array", "list": "array", "string[]": "array", "object[]": "array", "dict": "object", "map": "object", "float": "number", "bool": "boolean"}.get(schema, schema)}
        else:
            return []
    schema = resolve_ref(schema, root)
    errors: list[str] = []
    if "allOf" in schema:
        for part in schema["allOf"]:
            errors.extend(validate(value, part, root, path, strict_content))
    for keyword in ["anyOf", "oneOf"]:
        if keyword in schema:
            alternatives = schema[keyword]
            matches = [not validate(value, part, root, path, strict_content) for part in alternatives]
            if (keyword == "anyOf" and not any(matches)) or (keyword == "oneOf" and sum(matches) != 1):
                errors.append(f"{path}: value does not satisfy {keyword}")
    if "const" in schema and value != schema["const"]:
        errors.append(f"{path}: value does not match const")
    if "enum" in schema and value not in schema["enum"]:
        errors.append(f"{path}: value {value!r} is not in enum")
    schema_type = schema.get("type")
    if schema_type:
        types = schema_type if isinstance(schema_type, list) else [schema_type]
        if not any(type_matches(value, item) for item in types):
            errors.append(f"{path}: expected type {schema_type}, got {type(value).__name__}")
            return errors
    if isinstance(value, dict):
        properties = schema.get("properties", {})
        for key in schema.get("required", []):
            if key not in value:
                errors.append(f"{path}: required property missing: {key}")
            elif strict_content and value[key] is None:
                errors.append(f"{path}.{key}: unresolved null value")
            elif strict_content and isinstance(value[key], str) and not value[key].strip():
                errors.append(f"{path}.{key}: unresolved empty string")
        additional = schema.get("additionalProperties", True)
        if additional is False:
            for key in value:
                if key not in properties:
                    errors.append(f"{path}: additional property not allowed: {key}")
        elif isinstance(additional, dict):
            for key, item in value.items():
                if key not in properties:
                    errors.extend(validate(item, additional, root, f"{path}.{key}", strict_content))
        for key, subschema in properties.items():
            if key in value:
                errors.extend(validate(value[key], subschema, root, f"{path}.{key}", strict_content))
    if isinstance(value, list):
        if "minItems" in schema and len(value) < schema["minItems"]:
            errors.append(f"{path}: fewer than minItems {schema['minItems']}")
        if "maxItems" in schema and len(value) > schema["maxItems"]:
            errors.append(f"{path}: more than maxItems {schema['maxItems']}")
        if schema.get("uniqueItems") and len({json.dumps(item, sort_keys=True, ensure_ascii=False) for item in value}) != len(value):
            errors.append(f"{path}: items are not unique")
        if "items" in schema:
            for index, item in enumerate(value):
                errors.extend(validate(item, schema["items"], root, f"{path}[{index}]", strict_content))
    if isinstance(value, str):
        if "minLength" in schema and len(value) < schema["minLength"]:
            errors.append(f"{path}: shorter than minLength {schema['minLength']}")
        if "maxLength" in schema and len(value) > schema["maxLength"]:
            errors.append(f"{path}: longer than maxLength {schema['maxLength']}")
        if "pattern" in schema and re.search(schema["pattern"], value) is None:
            errors.append(f"{path}: string does not match pattern")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if "minimum" in schema and value < schema["minimum"]:
            errors.append(f"{path}: below minimum {schema['minimum']}")
        if "maximum" in schema and value > schema["maximum"]:
            errors.append(f"{path}: above maximum {schema['maximum']}")
    if isinstance(value, dict):
        if "minProperties" in schema and len(value) < schema["minProperties"]:
            errors.append(f"{path}: fewer than minProperties {schema['minProperties']}")
        if "maxProperties" in schema and len(value) > schema["maxProperties"]:
            errors.append(f"{path}: more than maxProperties {schema['maxProperties']}")
    return errors


SUPPORTED_SCHEMA_KEYS = {
    "type", "properties", "required", "additionalProperties", "items", "minItems", "maxItems", "uniqueItems",
    "minLength", "maxLength", "pattern", "minimum", "maximum", "minProperties", "maxProperties",
    "enum", "const", "anyOf", "oneOf", "allOf", "$ref", "default", "title", "description", "examples",
    "$schema", "$defs", "definitions", "format",
}


def unsupported_constraints(schema: Any, path: str = "$") -> list[str]:
    if not isinstance(schema, dict):
        return []
    errors = [f"{path}: unsupported JSON Schema constraint {key}" for key in schema if key not in SUPPORTED_SCHEMA_KEYS]
    for key in ["properties", "$defs", "definitions"]:
        if isinstance(schema.get(key), dict):
            for name, child in schema[key].items():
                errors.extend(unsupported_constraints(child, f"{path}.{key}.{name}"))
    for key in ["items", "additionalProperties"]:
        if isinstance(schema.get(key), dict):
            errors.extend(unsupported_constraints(schema[key], f"{path}.{key}"))
    for key in ["anyOf", "oneOf", "allOf"]:
        if isinstance(schema.get(key), list):
            for index, child in enumerate(schema[key]):
                errors.extend(unsupported_constraints(child, f"{path}.{key}[{index}]"))
    return errors


def nested_allows(contract: Any, parent: str, key: str) -> bool:
    spec = fields(contract).get(parent)
    if not isinstance(spec, dict):
        return True
    if is_json_schema(contract) and "$ref" in spec:
        spec = resolve_ref(spec, contract)
    properties = spec.get("properties", {})
    if key in properties:
        return True
    return spec.get("additionalProperties", True) is not False


def validate_result(result: dict[str, Any], contract: Any, strict_content: bool = True) -> list[str]:
    if is_json_schema(contract):
        root = contract
        schema = contract
    else:
        properties = fields(contract)
        root = {"type": "object", "properties": properties}
        schema = {"type": "object", "properties": properties, "required": list(properties)}
    errors = validate(result, schema, root, strict_content=strict_content)
    if is_json_schema(contract):
        errors.extend(unsupported_constraints(contract))
    required = schema.get("required", []) if is_json_schema(contract) else list(fields(contract))
    for key in required:
        if key not in result:
            errors.append(f"$.{key}: original contract field missing")
        elif strict_content and result[key] is None:
            errors.append(f"$.{key}: unresolved null value")
        elif strict_content and isinstance(result[key], str) and not result[key].strip():
            errors.append(f"$.{key}: unresolved empty string")
    if "case_id" not in result:
        errors.append("$.case_id: missing")
    return errors
