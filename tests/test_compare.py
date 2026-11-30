def test_numbers_equal_is_the_fifteen_digit_rounding_on_both_sides() -> None:
    """The pre-check that skips pairs too far apart to share 15 digits changes no answer: pairs
    a few units in the last place apart, either side of a 15-digit midpoint, across a power of
    ten, and random magnitudes, against the rounding of both numbers."""
    import math
    import random

    from xlrecalc._compare import _fifteen, numbers_equal

    rng = random.Random(15)
    pairs = []
    for _ in range(20000):
        x = rng.uniform(-1, 1) * 10.0 ** rng.randint(-300, 300)
        y = x
        for _ in range(rng.randint(0, 40)):
            y = math.nextafter(y, math.inf if rng.random() < 0.5 else -math.inf)
        pairs.append((x, y))
        digits = rng.randint(1, 10**14)
        e = rng.randint(-20, 20)
        mid = (digits + 0.5) * 10.0 ** (e - 14)  # near a 15-digit midpoint
        pairs.append((mid, math.nextafter(mid, math.inf)))
        pairs.append((math.nextafter(mid, -math.inf), mid * (1 + rng.uniform(-3e-14, 3e-14))))
        p = 10.0**e  # across a power of ten
        pairs.append((p, p * (1 - rng.uniform(0, 3e-15))))
        pairs.append((x, x * (1 + rng.uniform(-4e-14, 4e-14))))
    for a, b in pairs:
        if a == 0 or b == 0:
            continue
        expected = a == b or _fifteen(a) == _fifteen(b)
        assert numbers_equal(a, b) == expected, (a, b)
