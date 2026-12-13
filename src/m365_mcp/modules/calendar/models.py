"""Tool inputs and outputs for the calendar module (flat, snake_case)."""

from pydantic import BaseModel, Field


class Category(BaseModel):
    name: str = Field(description="The category name, exactly as Outlook spells it.")
    color: str | None = Field(
        description="Outlook's color name (for example 'Red' or 'DarkBlue'), or null for none."
    )


class CategoryList(BaseModel):
    categories: list[Category]
