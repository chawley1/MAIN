def get_container_number(container_number: str, destination_codes: list[str]) -> str | None:
    """
    Returns the shipping container number based on final destination codes.

    Returns the container number if:
      (1) The destination codes do not include GEO, OR
      (2) The destination codes include GEO along with at least one other code.

    Returns None if GEO is the sole destination code.

    Args:
        container_number: The shipping container identifier.
        destination_codes: List of final destination codes for the shipment.

    Returns:
        The container number, or None if ineligible.
    """
    has_geo = "GEO" in destination_codes
    has_other = any(code != "GEO" for code in destination_codes)

    if not has_geo or (has_geo and has_other):
        return container_number

    return None
