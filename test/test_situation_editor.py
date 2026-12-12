from hydraulic.ui.profile_situation import situation_name, situation_types


def test_situation_types_preserve_original_data():
    rows = [{"type": value} for value in (" ЛЕС ", "Лес", "Каменная  наброска", "каменная НАБРОСКА", None)]
    names = situation_types(rows)
    assert list(names.values()).count("лес") == 1
    assert "Лес" not in names.values()
    assert situation_name(names, " УРЕЗ   ВОДЫ ") == "урез воды"
    assert situation_name(names, "каменная наброска") == "Каменная наброска"
    assert situation_name(names, " Новый тип ") == "Новый тип"
    assert rows[0]["type"] == " ЛЕС "


def test_bank_orientation():
    from hydraulic.ui.profile_situation import bank_type

    points = [{"x": i, "y": y} for i, y in enumerate([1, 2, 3, 2, 1, 1, 1])]
    valid = set(range(len(points)))
    assert bank_type(points, valid, [(2, 4)], 1) == "бровка левая"
    assert bank_type(points, valid, [(2, 4)], 4) == "бровка правая"
    assert bank_type(points, valid, [], 1) == "бровка правая"
    assert bank_type(points, valid, [], 3) == "бровка левая"
    assert bank_type(points, valid, [], 5) == "бровка правая"
