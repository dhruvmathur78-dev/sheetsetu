"""Update 7 phone-flow logic: auto-advance once per load, step nav,
chart title/modebar spacing."""
import pandas as pd

from sheetsetu.flow import (
    CLEAN_STEP,
    STEPS,
    next_step,
    prev_step,
    should_auto_advance,
)
from sheetsetu.pivot_charts import make_chart


def test_auto_advance_once_per_loaded_source():
    # First load of anything advances.
    assert should_auto_advance("sample", None)
    assert should_auto_advance("upload:sales.xlsx:1234", None)
    # Same file still in uploader when user returns to Step 1: no yank.
    assert not should_auto_advance("upload:sales.xlsx:1234",
                                   "upload:sales.xlsx:1234")
    assert not should_auto_advance("sample", "sample")
    # A different file / source advances again.
    assert should_auto_advance("upload:other.xlsx:99",
                               "upload:sales.xlsx:1234")
    assert should_auto_advance("sample", "upload:sales.xlsx:1234")
    # Nothing loaded: never advance.
    assert not should_auto_advance(None, None)
    assert not should_auto_advance("", None)


def test_step_navigation_order():
    assert CLEAN_STEP == "2 · Clean"
    assert next_step(STEPS[0]) == CLEAN_STEP
    assert next_step(STEPS[-1]) is None
    assert prev_step(STEPS[0]) is None
    assert prev_step(CLEAN_STEP) == STEPS[0]
    assert next_step("bogus") is None
    assert prev_step("bogus") is None
    # Walking next from the start visits every step exactly once.
    seen, step = [], STEPS[0]
    while step is not None:
        seen.append(step)
        step = next_step(step)
    assert seen == STEPS


def test_chart_title_clears_modebar():
    df = pd.DataFrame({"City": ["Pune", "Delhi"], "Sales": [10, 5]})
    fig = make_chart(df, "bar", "City", "Sales", title="City wise total Sales")
    assert fig.layout.title.text == "City wise total Sales"
    assert fig.layout.title.xanchor == "left"
    assert fig.layout.margin.t >= 80
