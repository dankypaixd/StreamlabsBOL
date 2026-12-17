import service_levels as sl


def test_examples_from_user():
    # 11/19/26 0800 + 3D -> 11/24 ; despues de las 17:00 el dia 0 es el 20 -> 11/25
    assert sl.delivery_text("11/19/26 0800", "FL") == "11/24/26"
    assert sl.delivery_text("11/19/26 1356", "FL") == "11/24/26"
    assert sl.delivery_text("11/19/26 1800", "FL") == "11/25/26"
    assert sl.delivery_text("11/19/26 1700", "FL") == "11/24/26"
    assert sl.delivery_text("11/19/26 1701", "FL") == "11/25/26"


def test_labels_and_variants():
    assert sl.service_label("FL") == "3D"
    assert sl.service_label("tx2") == "3D"  # TX1/TX2/TX3 -> TX
    assert sl.service_label("PR") == "6D"
    assert sl.service_label("ZZ") == ""


def test_weekend_is_not_counted():
    # viernes 11/20/26 despues del cut-off -> dia 0 lunes 11/23 -> +3 = jueves 11/26
    assert sl.delivery_text("11/20/26 1800", "FL") == "11/26/26"
    # sabado -> dia 0 lunes
    assert sl.delivery_text("11/21/26 1000", "FL") == "11/26/26"


def test_zip_and_name_fallbacks():
    assert sl.state_from_zip("18202") == "PA"
    assert sl.state_from_zip("00979") == "PR"
    assert sl.state_from_name("San Juan 00979 Puerto Rico") == "PR"
    assert sl.state_from_name("Charleston West Virginia") == "WV"


def test_is_after_cutoff_only_after_1700():
    from service_levels import is_after_cutoff

    assert [is_after_cutoff(v) for v in ("11/20/26 1700", "11/20/26 0800", "11/20/26 0730", "")] == [False] * 4
    assert is_after_cutoff("11/20/26 1701") and is_after_cutoff("11/20/26 2054")


# ------------------------------------------------------------- push por POD (V10)


def test_a_pod_after_17_pushes_one_business_day_only_when_it_is_typed():
    ready = "11/19/26 1356"
    assert sl.delivery_text(ready, "FL", push=False) == "11/24/26"
    assert sl.delivery_text(ready, "FL", push=sl.needs_push(ready, "11/20/26 1830")) == "11/25/26"
    assert sl.delivery_text(ready, "FL", push=sl.needs_push(ready, "11/20/26 0800")) == "11/24/26"
    assert sl.delivery_text(ready, "FL", push=sl.needs_push(ready, "")) == "11/24/26"  # POD vacio no cuenta
    assert sl.delivery_text(ready, "FL", push=sl.needs_push(ready, "   ")) == "11/24/26"


def test_the_pod_cutoff_is_strictly_after_17_00_like_the_ready_date():
    assert not sl.is_pod_after_cutoff("11/20/26 1700")
    assert sl.is_pod_after_cutoff("11/20/26 1701")
    assert sl.is_pod_after_cutoff("11/20/26 17:01")
    assert sl.is_pod_after_cutoff("1830")  # solo la hora tambien sirve
    assert sl.is_pod_after_cutoff("18:30")
    assert not sl.is_pod_after_cutoff("11/20/26")  # solo fecha: sin hora no hay push
    assert not sl.is_pod_after_cutoff("abc")
    assert not sl.is_pod_after_cutoff("2561")  # hora imposible


def test_ready_and_pod_after_17_still_push_only_one_day():
    ready, pod = "11/19/26 1800", "11/20/26 1900"
    assert sl.needs_push(ready, pod)
    assert sl.delivery_text(ready, "FL", push=sl.needs_push(ready, pod)) == "11/25/26"  # no 11/26
    assert sl.delivery_text(ready, "FL") == "11/25/26"


def test_a_pushed_day_zero_skips_the_weekend():
    # viernes antes del cut-off + POD tarde -> dia 0 el lunes
    assert sl.delivery_text("11/20/26 1000", "FL", push=True) == "11/26/26"
    assert sl.needs_push("11/20/26 1000", "11/21/26 1800")
