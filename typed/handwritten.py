"""Hand-written models for ops that are not generated from info.json.

execute_api_request is a pass-through to the Microsoft Graph API using the
connector's own auth. It only accepts relative Graph paths under the tenant's
configured resource, so a caller cannot send the bearer token to another host.
"""
from __future__ import annotations

from typing import Any, Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator


class _HwIn(BaseModel):
    model_config = ConfigDict(extra="ignore", populate_by_name=True, coerce_numbers_to_str=True)


class _HwOut(BaseModel):
    model_config = ConfigDict(extra="allow")


def check_relative_graph_path(endpoint: str) -> str:
    """Accept only a relative path such as /users or /groups/{id}/members."""
    if not isinstance(endpoint, str) or not endpoint.startswith("/"):
        raise ValueError("endpoint must be a relative path starting with '/'")
    if endpoint.startswith("//"):
        raise ValueError("endpoint must not start with '//' (protocol-relative URL)")
    if "://" in endpoint or "\\" in endpoint:
        raise ValueError("absolute URLs and backslashes are not allowed in endpoint")
    if any(seg in ("..", ".") for seg in endpoint.split("?")[0].split("/")):
        raise ValueError("path traversal segments are not allowed in endpoint")
    if any(ch in endpoint for ch in ("\r", "\n", "\x00")):
        raise ValueError("control characters are not allowed in endpoint")
    return endpoint


class ExecuteApiRequestInput(_HwIn):
    method: Literal["GET", "POST", "PATCH", "PUT", "DELETE"] = Field(...)
    endpoint: str = Field(..., description="Relative Graph path, for example /users?$top=5")
    body: Optional[Any] = Field(None, description="JSON body for POST, PATCH or PUT")
    query: Optional[dict[str, Any]] = Field(None, description="Extra query parameters")

    @field_validator("endpoint")
    @classmethod
    def _relative_only(cls, value: str) -> str:
        return check_relative_graph_path(value)


class ExecuteApiRequestOutput(_HwOut):
    """Raw Graph JSON. Empty on 204. A 404 raises a ConnectorError (no value is returned)."""

    message: Optional[str] = None


class PickerOut(BaseModel):
    """Output of a dropdown option provider: a plain list of "Name [id]" strings.

    The offline mock is a Graph collection, so the shape is permissive on the items.
    """
    model_config = ConfigDict(extra="allow")

    value: list[Any] = Field(default_factory=list)
