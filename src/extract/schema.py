import json
import re
import importlib.util
import sys
from pathlib import Path
from pydantic import BaseModel


class FieldDef(BaseModel):
    name: str
    type: str
    description: str
    is_list: bool = False


class SchemaDef(BaseModel):
    name: str
    fields: list[FieldDef]


def load_schema(path: str) -> tuple[list[SchemaDef], dict[str, type[BaseModel]] | None]:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Schema not found: {path}")

    if p.suffix == ".py":
        return _load_py(p)
    elif p.suffix == ".md":
        return _load_md(p)
    else:
        raise ValueError(f"Unsupported schema format: {p.suffix} (use .py or .md)")


def _load_md(path: Path) -> tuple[list[SchemaDef], None]:
    schemas: list[SchemaDef] = []
    current: SchemaDef | None = None

    for line in path.read_text().splitlines():
        line = line.strip()
        if line.startswith("# "):
            if current:
                schemas.append(current)
            current = SchemaDef(name=line[2:].strip(), fields=[])
        elif line.startswith("- ") and current:
            parts = line[2:].split(":", 1)
            name = parts[0].strip()
            rest = parts[1].strip() if len(parts) > 1 else ""
            is_list = False
            ftype = "string"
            desc = rest

            if rest.startswith("list["):
                is_list = True
                m = re.match(r'list\[(\w+)\]\s*,\s*(.*)', rest)
                if m:
                    ftype = m.group(1).strip()
                    desc = m.group(2).strip()
                else:
                    m = re.match(r'list\[(\w+)\]', rest)
                    if m:
                        ftype = m.group(1).strip()
                        desc = ""
            elif desc:
                for t in ("float", "int", "number", "date"):
                    if t in desc.lower():
                        ftype = t
                        break

            current.fields.append(FieldDef(name=name, type=ftype, description=desc, is_list=is_list))

    if current:
        schemas.append(current)
    return schemas, None


def _load_py(path: Path) -> tuple[list[SchemaDef], dict[str, type[BaseModel]]]:
    mod_name = path.stem
    spec = importlib.util.spec_from_file_location(mod_name, path)
    if not spec or not spec.loader:
        raise RuntimeError(f"Could not load {path}")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[mod_name] = mod
    spec.loader.exec_module(mod)

    models: dict[str, type[BaseModel]] = {}
    schemas: list[SchemaDef] = []
    for name in dir(mod):
        obj = getattr(mod, name)
        if isinstance(obj, type) and issubclass(obj, BaseModel) and obj is not BaseModel:
            models[name] = obj
            fields = []
            for fname, finfo in obj.model_fields.items():
                ftype = str(finfo.annotation) if finfo.annotation else "string"
                desc = finfo.description or ""
                fields.append(FieldDef(name=fname, type=ftype, description=desc))
            schemas.append(SchemaDef(name=name, fields=fields))
    return schemas, models


def _pytype(field: FieldDef) -> str:
    t = field.type.lower()
    if "float" in t or "number" in t:
        return "number"
    if "int" in t:
        return "integer"
    if "date" in t:
        return "string"
    return "string"


def schema_to_json_schema(schemas: list[SchemaDef]) -> dict:
    props = {}
    for s in schemas:
        is_tabular = any(f.is_list for f in s.fields)
        item_props = {}
        required = []
        for f in s.fields:
            item_props[f.name] = {
                "type": _pytype(f),
                "description": f.description,
            }
            required.append(f.name)

        item_schema = {
            "type": "object",
            "properties": item_props,
            "required": required,
            "additionalProperties": False,
        }
        if is_tabular:
            props[s.name] = {
                "type": "array",
                "items": item_schema,
                "description": f"List of {s.name}",
            }
        else:
            props[s.name] = {
                **item_schema,
                "description": s.name,
            }

    return {
        "type": "object",
        "properties": props,
        "required": list(props.keys()),
        "additionalProperties": False,
    }


def schema_to_text(schemas: list[SchemaDef]) -> str:
    schema = schema_to_json_schema(schemas)
    lines = [
        "Extract data according to this JSON schema.",
        "",
        "```json",
        json.dumps(schema, indent=2, ensure_ascii=False),
        "```",
        "",
        "Return an object matching this schema. Use null for missing values.",
    ]
    return "\n".join(lines)
