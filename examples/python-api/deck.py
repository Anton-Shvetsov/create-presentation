"""The quickstart deck written against the Python API instead of a deck file.

Use the API for generated decks (slides from data) or when a deck needs code everywhere;
for ordinary talks prefer deck.yaml (examples/quickstart) and put custom drawing in blocks.py.

    create-presentation build examples/python-api        # or: python examples/python-api/deck.py
"""
from create_presentation import Deck, R

SRC = "Doe & Roe (2025), “A study of examples”, §3"

deck = Deck(theme="blue", lang="en")

deck.title("How examples teach", subtitle="A short talk built with create-presentation",
           meta=["Doe, J., & Roe, R. (2025). A study of examples. Journal of Samples."],
           speech="Good afternoon. Today I will show how a few good examples can teach more than a long manual.")

s = deck.content("Three steps", source=SRC,
                 speech="The method has three steps. First we collect examples, then we pick the clearest, then we test.")
s.steps(s.rows(2)[0], [("Collect", "many examples"), ("Pick", "the clearest"), ("Test", "on new readers")])
s.stats(s.rows(2)[1], [("72 %", "learned faster"), ("×2", "fewer questions", "warm"), ("5 min", "to start")],
        direction="cols")
s.takeaway("A few ==clear examples== beat a long manual")

s = deck.content("What worked and what did not", source=SRC,
                 speech="Two things worked well, and one did not.")
left, right = s.cols(2, box=s.rows(2, heights=[2, 1])[0])
s.card(left, "Worked", "- short, complete examples\n- one idea per example", tone="accent", tsize=20, bsize=17)
s.card(right, "Did not work", "- examples without explanation", tone="warm", tsize=20, bsize=17)
s.takeaway([R("Explain "), R("why", bold=True, color="warm"), R(" an example works")])

deck.references(["Doe, J., & Roe, R. (2025). *A study of examples.* Journal of Samples, 1(2), 3–4."])
deck.build("out")
