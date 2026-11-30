# -*- coding: utf-8 -*-
from sanbi_reformat.lib import *

def test_verse_prefix():
    assert strip_verse_prefix([('t', u'1:人生')])[0] == [('t', u'人生')]
    assert strip_verse_prefix([('t', u'５つのパンと')])[1] is False

def test_align_reading():
    r = align_reading(u'麗しい方　尊き神', u'うるわしいかた　とうときかみ')
    assert line_text(r, True) == u'麗《うるわ》しい方《かた》　尊《とうと》き神《かみ》'

def test_paren_ruby():
    items, n = paren_to_ruby([('t', u'恵（めぐ）みを')])
    assert n == 1 and items[0] == ('r', u'恵', u'めぐ')

def test_wrap_prefers_phrase_gaps():
    lines = wrap_line([('t', u'まとう　輝く王に　すべての民　喜び歌え')], 14.5)
    assert len(lines) == 2 and all(line_w(l) <= 14.5 for l in lines)

def test_chunking():
    mk = lambda n: [{'items': [('t', 'x')]} for _ in range(n)]
    assert [len(c) for c in chunk_block(mk(5))] == [5]
    assert [len(c) for c in chunk_block(mk(6))] == [3, 3]
    assert [len(c) for c in chunk_block(mk(9))] == [3, 3, 3]
