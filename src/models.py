from pydantic import BaseModel
from typing import List, Union, Literal


class Title(BaseModel):
    type: Literal["title"] = "title"
    content: str


class Text(BaseModel):
    type: Literal["text"] = "text"
    content: str


class TableBlock(BaseModel):
    type: Literal["table"] = "table"
    content: str = ""
    headers: List[str] = []
    rows: List[List[str]] = []


PageElement = Union[Title, Text, TableBlock]


class Page(BaseModel):
    page: int
    elements: List[PageElement] = []


class Document(BaseModel):
    pages: List[Page] = []


_TYPES: dict = {"title": Title, "text": Text, "table": TableBlock,
                "plain_text": Text, "markdown_table": TableBlock}
_FIELDS: dict = {t: set(cls.model_fields) for t, cls in _TYPES.items()}  # type: ignore[attr-defined]


def element_from_dict(d: dict) -> PageElement | None:
    t = d.get("type")
    if not isinstance(t, str):
        return None
    cls = _TYPES.get(t)
    if not cls:
        return None
    try:
        fields = _FIELDS[t]
        return cls(**{k: v for k, v in d.items() if k in fields})  # type: ignore[operator]
    except Exception:
        return None
