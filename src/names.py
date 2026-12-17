"""Team-name matching and big-club ordering. No odds, no trading."""
import re
import unicodedata

_DROP = {
    'fc', 'afc', 'cf', 'sv', 'ac', 'rc', 'ogc', 'sc', 'club', 'de', 'the', 'calcio',
    'ssc', 'as', 'sk', 'losc', 'ud', 'cd', 'fk', 'bk', 'if',
}
_REPL = (
    ('man united', 'manchester united'),
    ('man utd', 'manchester united'),
    ('man city', 'manchester city'),
    ('nottm forest', 'nottingham forest'),
    ('nottm', 'nottingham'),
    ('inter milan', 'internazionale'),
    ('internazionale milano', 'internazionale'),
    ('fc internazionale', 'internazionale'),
    ('psg', 'paris saint germain'),
    ('paris saint-germain', 'paris saint germain'),
    ('wolves', 'wolverhampton'),
    ('spurs', 'tottenham'),
    ('atletico', 'atletico'),
    ('atlético', 'atletico'),
)

# Earlier = bigger club. Used only to sort the daily list.
_BIG = (
    ('real', 'madrid'),
    ('barcelona',),
    ('manchester', 'city'),
    ('bayern',),
    ('liverpool',),
    ('paris', 'saint', 'germain'),
    ('arsenal',),
    ('internazionale',),
    ('chelsea',),
    ('manchester', 'united'),
    ('atletico', 'madrid'),
    ('juventus',),
    ('dortmund',),
    ('napoli',),
    ('tottenham',),
    ('milan',),
    ('leipzig',),
    ('newcastle',),
    ('benfica',),
    ('porto',),
    ('ajax',),
)


def fold(text):
    text = unicodedata.normalize('NFKD', text or '')
    text = ''.join(ch for ch in text if not unicodedata.combining(ch))
    return text.lower()


def tokens(name):
    text = fold(name).replace('&', ' ').replace('-', ' ')
    for src, dst in _REPL:
        text = text.replace(src, dst)
    out = []
    for token in re.findall(r'[a-z0-9]+', text):
        if token in _DROP:
            continue
        if token == 'inter':
            token = 'internazionale'
        out.append(token)
    return out


def same_team(left, right):
    a, b = tokens(left), tokens(right)
    if not a or not b:
        return False
    if a == b:
        return True
    sa, sb = set(a), set(b)
    if sa <= sb or sb <= sa:
        # "Manchester" alone must not swallow both City and United.
        if sa == {'manchester'} or sb == {'manchester'} or sa == {'real'} or sb == {'real'}:
            return False
        return True
    if len(a) >= 2 and len(b) >= 2 and a[-1] == b[-1] and (a[0] == b[0] or a[0] in b or b[0] in a):
        return True
    return False


def _rank_one(name):
    have = tokens(name)
    if not have:
        return 1000
    hset = set(have)
    for index, need in enumerate(_BIG):
        if set(need) <= hset:
            return index
    return 1000


def club_rank(home, away):
    """Lower number = a bigger club is in the match."""
    return min(_rank_one(home), _rank_one(away))
