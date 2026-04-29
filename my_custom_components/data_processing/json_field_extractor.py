import json

from lfx.custom.custom_component.component import Component
from lfx.io import MessageTextInput, Output
from lfx.schema.message import Message


def _parse_field_names(value: str | None) -> list[str]:
    if not value:
        return []
    normalized = value.replace("，", ",")
    return [f.strip() for f in normalized.split(",") if f.strip()]


def _build_outputs(field_value: str | None) -> list[dict]:
    fields = _parse_field_names(field_value)
    return [
        Output(
            display_name=field,
            name=field,
            method=f"extract_{field}",
            types=["Message"],
            group_outputs=True,
        ).to_dict()
        for field in fields
    ]


class JsonFieldExtractor(Component):
    display_name = "JSON Field Extractor"
    description = (
        "Extract fields from JSON into separate outputs. "
        "Usage: edit Field Names (comma-separated), press Enter to update outputs."
    )
    icon = "split"
    name = "JsonFieldExtractor"

    inputs = [
        MessageTextInput(
            name="json_input",
            display_name="JSON Input",
            info="JSON string to extract fields from",
            required=True,
        ),
        MessageTextInput(
            name="field_names",
            display_name="Field Names",
            info=(
                "Comma-separated field names to extract (supports ，). "
                "Press Enter to update outputs. Example: url,sheet_name"
            ),
            required=True,
            real_time_refresh=True,
        ),
    ]

    outputs = []

    async def update_frontend_node(self, new_frontend_node: dict, current_frontend_node: dict):
        """Sync outputs when component is loaded in the editor."""
        new_frontend_node = await super().update_frontend_node(new_frontend_node, current_frontend_node)
        current_fields = new_frontend_node.get("template", {}).get("field_names", {}).get("value", "")
        if current_fields:
            new_frontend_node["outputs"] = _build_outputs(current_fields)
        return new_frontend_node

    def update_outputs(self, frontend_node, field_name, field_value):
        if field_name == "field_names":
            frontend_node["outputs"] = _build_outputs(field_value)
        return frontend_node

    def __getattr__(self, name):
        if name.startswith("extract_"):
            field = name[len("extract_") :]

            def extractor():
                data = self._parse_json()
                return Message(text=str(data.get(field, "")))

            return extractor
        return super().__getattr__(name)

    def _parse_json(self) -> dict:
        raw = self.json_input.strip()
        return json.loads(raw)
