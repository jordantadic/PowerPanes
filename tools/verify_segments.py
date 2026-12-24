"""Check a split deck against the proven recipe, straight from the file format.

    python tools/verify_segments.py <deck.pptx> [--expect-slides N]

Reads what PowerPoint actually wrote rather than trusting the add-in's own report, which is
the only way to catch a silently rejected call. Checks, per segment slide:

  * the trim describes a segment that touches its neighbours with no gap or overlap
  * the play effect's duration equals the segment length
  * the gradient bar's delay equals the same length
  * bookmarks are gone, and the gradient bar is present
  * slides after the first carry Fade 0.7 s
  * every slide points at the SAME embedded media part (the video is shared, not copied)
  * poster frames differ from each other

Note two traps this parser handles, both found on 2026-11-24:
  * p14:trim OMITS a zero attribute, so `st` or `end` can simply be absent.
  * p14:trim `end` is milliseconds cut from the END, not an end time.
"""
import hashlib
import os
import re
import sys
import zipfile

TRIM = re.compile(r'<p14:trim(?P<attrs>[^>]*)/>')
PLAY_DUR = re.compile(r'<p:cmd type="call" cmd="playFrom\([^)]*\)"><p:cBhvr><p:cTn id="\d+" dur="(\d+)"')
BAR_DELAY = re.compile(r'<p:par><p:cTn id="\d+" fill="hold"><p:stCondLst><p:cond delay="(\d+)"/></p:stCondLst>'
                       r'<p:childTnLst><p:par><p:cTn id="\d+" presetID="2" presetClass="entr"')
MEDIA_EMBED = re.compile(r'<p14:media[^>]*r:embed="([^"]+)"')
RELS = re.compile(r'Id="([^"]+)"[^>]*Target="([^"]+)"')
VIDEO_PIC = re.compile(r'<p:pic>(?:(?!</p:pic>).)*a:videoFile.*?</p:pic>', re.S)
BLIP = re.compile(r'<a:blip r:embed="([^"]+)"')
TRANSITION = re.compile(r'<p:transition[^>]*p14:dur="(\d+)"[^>]*>')


def slide_names(z):
    names = [n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)]
    return sorted(names, key=lambda n: int(re.search(r'(\d+)', n.rsplit('/', 1)[1]).group(1)))


def trim_of(xml):
    """(st, end) in ms. A zero attribute is omitted by PowerPoint, so default both to 0."""
    m = TRIM.search(xml)
    if not m:
        return 0, 0
    attrs = m.group('attrs')
    st = re.search(r'st="([\d.]+)"', attrs)
    end = re.search(r'end="([\d.]+)"', attrs)
    return (float(st.group(1)) if st else 0.0, float(end.group(1)) if end else 0.0)


def main(argv):
    if len(argv) < 2:
        print(__doc__)
        return 2
    path = argv[1]
    expect = None
    if '--expect-slides' in argv:
        expect = int(argv[argv.index('--expect-slides') + 1])

    z = zipfile.ZipFile(path)
    slides = slide_names(z)
    problems = []
    rows = []

    for name in slides:
        xml = z.read(name).decode('utf-8')
        n = int(re.search(r'(\d+)', name.rsplit('/', 1)[1]).group(1))
        rels = z.read('ppt/slides/_rels/slide%d.xml.rels' % n).decode()
        rmap = dict(RELS.findall(rels))

        st, end = trim_of(xml)
        play = PLAY_DUR.search(xml)
        delay = BAR_DELAY.search(xml)
        embed = MEDIA_EMBED.search(xml)
        pic = VIDEO_PIC.search(xml)

        if not embed or not pic:
            problems.append('slide %d has no video' % n)
            continue

        blip = BLIP.search(pic.group(0)).group(1)
        poster_part = rmap[blip].replace('../', 'ppt/')
        poster = hashlib.sha1(z.read(poster_part)).hexdigest()[:12]

        rows.append({
            'n': n,
            'st': st,
            'end': end,
            'play': int(play.group(1)) if play else None,
            'delay': int(delay.group(1)) if delay else None,
            'media': rmap[embed.group(1)],
            'poster': poster,
            'bookmarks': len(re.findall(r'<p14:bmk ', xml)),
            'bar': 'Gradient (bottom)' in xml,
            'fade': '<p:fade/>' in xml,
            'fade_ms': TRANSITION.findall(xml),
        })

    # The full duration has to be derived: st + length + end = duration on every slide.
    durations = set()
    for r in rows:
        if r['play'] is not None:
            durations.add(int(round(r['st'] + r['play'] + r['end'])))
    duration = max(durations) if durations else 0
    if len(durations) > 1:
        problems.append('slides disagree on the video length: %s' % sorted(durations))

    print('%s' % os.path.basename(path))
    print('video length implied by the trims: %d ms' % duration)
    print()
    header = '%-7s %-22s %-9s %-9s %-7s %-5s %-6s %s'
    print(header % ('slide', 'segment (ms)', 'play dur', 'bar delay', 'bmks', 'bar', 'fade', 'poster'))

    for i, r in enumerate(rows):
        seg_start = r['st']
        seg_end = duration - r['end']
        length = int(round(seg_end - seg_start))
        print(header % (
            r['n'],
            '%d..%d' % (seg_start, seg_end),
            r['play'],
            r['delay'],
            r['bookmarks'],
            'yes' if r['bar'] else 'NO',
            (','.join(r['fade_ms']) if r['fade'] else 'none'),
            r['poster'],
        ))

        if r['play'] != length:
            problems.append('slide %d: play duration %s but the segment is %d ms'
                            % (r['n'], r['play'], length))
        if r['delay'] != length:
            problems.append('slide %d: gradient delay %s but the segment is %d ms'
                            % (r['n'], r['delay'], length))
        if r['bookmarks']:
            problems.append('slide %d still has %d bookmark(s); segments replace them'
                            % (r['n'], r['bookmarks']))
        if not r['bar']:
            problems.append('slide %d has no "Gradient (bottom)" shape' % r['n'])
        if i > 0 and not (r['fade'] and '700' in r['fade_ms']):
            problems.append('slide %d is not Fade 0.7 s (found %s)' % (r['n'], r['fade_ms'] or 'none'))
        if i > 0:
            previous_end = duration - rows[i - 1]['end']
            if abs(previous_end - seg_start) > 5:
                problems.append('slides %d and %d do not touch: %d vs %d'
                                % (rows[i - 1]['n'], r['n'], previous_end, seg_start))

    print()
    media_parts = set(r['media'] for r in rows)
    print('media parts referenced: %s' % ', '.join(sorted(media_parts)))
    if len(media_parts) != 1:
        problems.append('the slides point at %d different media parts, so the video was copied '
                        'rather than shared' % len(media_parts))

    posters = [r['poster'] for r in rows]
    print('poster frames: %d slide(s), %d distinct' % (len(posters), len(set(posters))))
    if len(set(posters)) != len(posters):
        problems.append('some slides share a poster frame, so at least one SetDisplayPicture '
                        'call was rejected and left the old poster behind')

    if expect is not None and len(rows) != expect:
        problems.append('expected %d slides, found %d' % (expect, len(rows)))

    print()
    if problems:
        print('FAIL')
        for p in problems:
            print('  - %s' % p)
        return 1
    print('PASS: every segment slide matches the recipe.')
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))
