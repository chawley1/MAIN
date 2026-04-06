from shipping_container import get_container_number


def test_no_geo_returns_container():
    # (1) Destinations do not include GEO → return container number
    assert get_container_number("CONT-001", ["USA", "CAN"]) == "CONT-001"
    assert get_container_number("CONT-002", ["JPN"]) == "CONT-002"
    assert get_container_number("CONT-003", []) == "CONT-003"


def test_geo_only_returns_none():
    # GEO is the sole destination → do not return container number
    assert get_container_number("CONT-004", ["GEO"]) is None


def test_geo_with_other_returns_container():
    # (2) Destinations include GEO and at least one other → return container number
    assert get_container_number("CONT-005", ["GEO", "USA"]) == "CONT-005"
    assert get_container_number("CONT-006", ["GEO", "CAN", "MEX"]) == "CONT-006"
    assert get_container_number("CONT-007", ["USA", "GEO"]) == "CONT-007"


if __name__ == "__main__":
    test_no_geo_returns_container()
    test_geo_only_returns_none()
    test_geo_with_other_returns_container()
    print("All tests passed.")
