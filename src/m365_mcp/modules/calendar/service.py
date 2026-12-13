"""Graph calls for the calendar tools. Knows nothing about MCP."""

from typing import Any

from m365_mcp.graph import GraphClient
from m365_mcp.modules.calendar.models import Category

# Graph's categoryColor values preset0..preset24, in order.
PRESET_COLORS = (
    "Red",
    "Orange",
    "Brown",
    "Yellow",
    "Green",
    "Teal",
    "Olive",
    "Blue",
    "Purple",
    "Cranberry",
    "Steel",
    "DarkSteel",
    "Gray",
    "DarkGray",
    "Black",
    "DarkRed",
    "DarkOrange",
    "DarkBrown",
    "DarkYellow",
    "DarkGreen",
    "DarkTeal",
    "DarkOlive",
    "DarkBlue",
    "DarkPurple",
    "DarkCranberry",
)


def color_name(value: str | None) -> str | None:
    """'preset7' -> 'Blue'; 'none' or anything unknown -> None (unknown ones as-is)."""
    if not value or value == "none":
        return None
    if value.startswith("preset") and value[6:].isdigit():
        index = int(value[6:])
        if index < len(PRESET_COLORS):
            return PRESET_COLORS[index]
    return value


def list_categories(graph: GraphClient) -> list[Category]:
    """The mailbox's master category list, sorted by name."""
    items: list[dict[str, Any]] = graph.get_all("/me/outlook/masterCategories").items
    categories = [
        Category(name=item["displayName"], color=color_name(item.get("color"))) for item in items
    ]
    return sorted(categories, key=lambda category: category.name.casefold())
