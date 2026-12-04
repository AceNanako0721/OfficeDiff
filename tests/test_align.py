from officediff.core.align import align, text_similarity


def test_equal_and_insert():
    assert align(list("abc"), list("abxc")) == [(0, 0), (1, 1), (None, 2), (2, 3)]


def test_delete():
    assert align(list("abc"), list("ac")) == [(0, 0), (1, None), (2, 1)]


def test_modified_pairing():
    left = ["hello world", "foo bar baz"]
    right = ["hello world!", "totally new", "foo bar bax"]
    pairs = align(left, right, similarity=text_similarity, threshold=0.6)
    assert pairs == [(0, 0), (None, 1), (1, 2)]


def test_no_similarity_means_remove_then_add():
    assert align(["a"], ["b"]) == [(0, None), (None, 0)]
