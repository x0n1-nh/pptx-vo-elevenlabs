"""Tests for 2.2: placeholder guard, end of slide on the last animated element, video export."""
import re
import shutil
import subprocess
import sys
from types import SimpleNamespace

import pytest
from pptx.oxml import parse_xml

from conftest import P, _new_deck, _slide, add_legacy_comments
from test_vo import adv_ms, load_module, slide_xml


# --------------------------------------------------------------------------- placeholders

@pytest.fixture
def deck_placeholders(tmp_path):
    """Slide 1: placeholder in the VO: text. Slide 2: placeholder only on the slide itself."""
    prs = _new_deck()
    s1, s2 = _slide(prs, "One"), _slide(prs, "Two")
    add_legacy_comments(prs, s1, ["VO: Report it to [IT CONTACT] right away. [pause: 0.5] Thanks."])
    add_legacy_comments(prs, s2, ["VO: Welcome."])
    s2.placeholders[1].text = "Training for [COMPANY NAME]"
    path = tmp_path / "template.pptx"
    prs.save(path)
    return path


def test_placeholder_in_vo_blocks_before_spending(run, api, deck_placeholders):
    p = run(deck_placeholders.name, "-y")
    assert p.returncode == 1 and "1 placeholder(s)" in p.out and "No credits spent" in p.out, p.out
    assert api.tts_calls == []


def test_preview_lists_placeholders(run, api, deck_placeholders):
    p = run(deck_placeholders.name, "--preview")
    assert p.returncode == 0, p.out
    assert re.search(r"slide  1 \(voice\)  \[IT CONTACT\]", p.out)
    assert re.search(r"slide  2 \(slide\)  \[COMPANY NAME\]", p.out)
    assert "pause" not in p.out.split("placeholders still to fill in")[1]   # [pause: …] is not a placeholder


@pytest.mark.parametrize("flag", ["--allow-placeholders", "--ignora-segnaposto"])
def test_placeholders_can_be_allowed(run, api, deck_placeholders, flag):
    p = run(deck_placeholders.name, "-y", flag)
    assert p.returncode == 0 and len(api.tts_calls) == 2, p.out


def test_placeholders_allowed_with_fake(run, api, deck_placeholders):
    p = run(deck_placeholders.name, "--fake", key=None, voice=None)
    assert p.returncode == 0 and "allowed with --fake" in p.out, p.out


def test_slide_placeholder_alone_does_not_block(run, api, tmp_path):
    prs = _new_deck()
    s = _slide(prs, "One")
    add_legacy_comments(prs, s, ["VO: Welcome."])
    s.placeholders[1].text = "See [1]"
    prs.save(tmp_path / "cite.pptx")
    p = run("cite.pptx", "-y")
    assert p.returncode == 0 and len(api.tts_calls) == 1, p.out


def test_eleven_v3_tags_are_not_placeholders(run, api, tmp_path):
    prs = _new_deck()
    add_legacy_comments(prs, _slide(prs, "One"), ["VO: [whispers] This stays between us."])
    prs.save(tmp_path / "v3.pptx")
    p = run("v3.pptx", "-y", "--model", "eleven_v3")
    assert p.returncode == 0 and len(api.tts_calls) == 1, p.out


# --------------------------------------------------------------------------- delays inside a click

def add_delayed_click(slide, delay_ms):
    """One click that shows the title at once and the body delay_ms later ("With Previous" + delay)."""
    t, b = slide.shapes.title.shape_id, slide.placeholders[1].shape_id

    def effect(cid, spid, node, delay):
        return (f'<p:par><p:cTn id="{cid}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" '
                f'nodeType="{node}"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>'
                f'<p:set><p:cBhvr><p:cTn id="{cid + 1}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/>'
                f'</p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst>'
                f'<p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to>'
                f'<p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>')
    slide._element.append(parse_xml(
        f'<p:timing xmlns:p="{P}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" '
        f'nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" '
        f'nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst>'
        '<p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        + effect(5, t, "clickEffect", 0) + effect(7, b, "withEffect", delay_ms) +
        '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
        '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'))


def test_slide_waits_for_an_item_delayed_inside_its_click(run, api, tmp_path):
    prs = _new_deck()
    voiced, silent = _slide(prs, "Voiced"), _slide(prs, "Silent")
    add_legacy_comments(prs, voiced, ["VO: Short line."])
    add_delayed_click(voiced, 9000)
    add_delayed_click(silent, 6000)
    prs.save(tmp_path / "delay.pptx")
    p = run("delay.pptx", "-y")
    assert p.returncode == 0, p.out
    x = slide_xml(tmp_path / "delay_vo.pptx", 1)
    starts = [int(d) for d in re.findall(r'nodeType="withEffect">\s*<p:stCondLst><p:cond delay="(\d+)"', x)]
    last = max(starts)
    assert last >= 9000 and adv_ms(x) >= last + 2000          # the delayed item is shown, then 2 s of tail
    assert "after the voice, so the slide stays on screen longer" in p.out
    assert adv_ms(slide_xml(tmp_path / "delay_vo.pptx", 2)) >= 6000 + 2000   # silent slide too


# --------------------------------------------------------------------------- video: platform checks

not_windows = pytest.mark.skipif(sys.platform.startswith("win"), reason="checks the refusal on other systems")


@not_windows
def test_video_needs_windows_and_spends_nothing(run, api, deck_comments):
    p = run(deck_comments.name, "-y", "--video")
    assert p.returncode == 1 and "needs Windows" in p.out and api.tts_calls == []


@not_windows
def test_video_only_needs_windows(run, api, deck_comments):
    p = run(deck_comments.name, "--video-only")
    assert p.returncode == 1 and "needs Windows" in p.out


def test_video_rejects_manual(run, api, deck_comments):
    p = run(deck_comments.name, "-y", "--video", "--manual")
    assert p.returncode == 1 and "remove --manual" in p.out and api.tts_calls == []


# --------------------------------------------------------------------------- flash detection and repair

def ffmpeg(*args):
    subprocess.run(["ffmpeg", "-v", "error", "-y", *map(str, args)], check=True)


def clip(path, *segments):
    """MP4 at 30 fps made of (colour, frames) segments, with a tone as audio."""
    inputs, chains = [], []
    for k, (colour, frames) in enumerate(segments):
        inputs += ["-f", "lavfi", "-i", f"color=c={colour}:s=320x180:r=30"]
        chains.append(f"[{k}]trim=end_frame={frames},setpts=PTS-STARTPTS[v{k}]")
    total = sum(f for _, f in segments) / 30
    fc = ";".join(chains) + ";" + "".join(f"[v{k}]" for k in range(len(segments))) + \
        f"concat=n={len(segments)}:v=1:a=0,format=yuv420p[v]"
    ffmpeg(*inputs, "-f", "lavfi", "-i", f"sine=frequency=300:duration={total}", "-filter_complex", fc,
           "-map", "[v]", "-map", f"{len(segments)}:a", "-c:v", "libx264", "-crf", "18", "-r", "30",
           "-c:a", "aac", "-shortest", path)
    return path


def test_flash_is_found(tmp_path):
    mod = load_module()
    n, flashes, doubtful = mod.find_flashes(clip(tmp_path / "f.mp4", ("0x808080", 40), ("magenta", 2),
                                                 ("0x808080", 48)))
    assert n == 90 and [(i, k) for i, _, k, _ in flashes] == [(40, 2)] and doubtful == []


def test_slide_change_is_not_a_flash(tmp_path):
    mod = load_module()
    _, flashes, doubtful = mod.find_flashes(clip(tmp_path / "c.mp4", ("0x808080", 45), ("blue", 45)))
    assert flashes == [] and doubtful == []


def test_flash_right_on_a_slide_change_is_found(tmp_path):
    mod = load_module()
    _, flashes, _ = mod.find_flashes(clip(tmp_path / "c.mp4", ("0x808080", 45), ("magenta", 1), ("blue", 44)))
    assert [(i, k) for i, _, k, _ in flashes] == [(45, 1)]


def test_motion_up_to_a_slide_change_is_not_a_flash(tmp_path):
    """An animation (or an embedded video) that runs until the slide changes must be left alone."""
    mod = load_module()
    ffmpeg("-f", "lavfi", "-i", "testsrc2=s=320x180:r=30:d=3", "-f", "lavfi", "-i",
           "color=c=0x305070:s=320x180:r=30:d=3", "-filter_complex", "[0][1]concat=n=2:v=1:a=0,format=yuv420p",
           "-c:v", "libx264", "-crf", "18", tmp_path / "m.mp4")
    _, flashes, doubtful = mod.find_flashes(tmp_path / "m.mp4")
    assert flashes == [] and doubtful == []


def test_long_isolated_frame_is_only_doubtful(tmp_path):
    """PowerPoint sometimes writes a still slide as one frame lasting about a second."""
    mod = load_module()
    for name, colour in (("gray", "0x808080"), ("pink", "magenta")):
        ffmpeg("-f", "lavfi", "-i", f"color=c={colour}:s=320x180", "-frames:v", "1", tmp_path / f"{name}.png")
    # 10 normal frames, one pink frame lasting 1 s, 10 normal frames (variable frame rate, like PowerPoint)
    entries = [("gray", 1 / 30)] * 10 + [("pink", 1.0)] + [("gray", 1 / 30)] * 10
    (tmp_path / "list.txt").write_text("".join(f"file '{n}.png'\nduration {d:.6f}\n" for n, d in entries)
                                       + "file 'gray.png'\n")
    ffmpeg("-f", "concat", "-safe", "0", "-i", tmp_path / "list.txt", "-fps_mode", "vfr",
           "-c:v", "libx264", "-pix_fmt", "yuv420p", tmp_path / "vfr.mp4")
    _, flashes, doubtful = mod.find_flashes(tmp_path / "vfr.mp4")
    assert flashes == [] and len(doubtful) == 1 and doubtful[0][1] == pytest.approx(10 / 30, abs=0.05)


def test_repair_removes_flash_and_keeps_length(tmp_path):
    mod = load_module()
    src = clip(tmp_path / "f.mp4", ("0x808080", 40), ("magenta", 2), ("0x808080", 48))
    _, flashes, _ = mod.find_flashes(src)
    mod.repair_flashes(src, flashes, tmp_path / "fixed.mp4", 30)
    _, after, _ = mod.find_flashes(tmp_path / "fixed.mp4")
    assert after == []
    assert mod.probe_duration(tmp_path / "fixed.mp4") == pytest.approx(mod.probe_duration(src), abs=0.1)


# --------------------------------------------------------------------------- export flow (PowerPoint simulated)

def fake_exporter(*results):
    """Stands in for PowerPoint: each export call 'produces' the next file in results."""
    calls = []

    def exporter(pptx, mp4, height, cfg):
        shutil.copyfile(results[min(len(calls), len(results) - 1)], mp4)
        calls.append(mp4)
    exporter.calls = calls
    return exporter


@pytest.fixture
def clips(tmp_path):
    return {"flashed": clip(tmp_path / "flashed.mp4", ("0x808080", 40), ("magenta", 2), ("0x808080", 48)),
            "clean": clip(tmp_path / "clean.mp4", ("0x808080", 90))}


def test_export_retries_when_powerpoint_adds_flashes(tmp_path, clips, deck_plain, capsys):
    mod = load_module()
    exporter = fake_exporter(clips["flashed"], clips["clean"])
    ok = mod.export_video(deck_plain, tmp_path / "out.mp4", SimpleNamespace(video_height=1080), mod.CFG, exporter)
    assert ok and len(exporter.calls) == 2
    assert mod.find_flashes(tmp_path / "out.mp4")[1] == []
    assert "exporting again (1/2)" in capsys.readouterr().out


def test_export_repairs_flashes_that_keep_coming_back(tmp_path, clips, deck_plain, capsys):
    mod = load_module()
    exporter = fake_exporter(clips["flashed"])
    ok = mod.export_video(deck_plain, tmp_path / "out.mp4", SimpleNamespace(video_height=1080), mod.CFG, exporter)
    out = capsys.readouterr().out
    assert ok and len(exporter.calls) == 3 and "removing 1 flash(es) at 0:01.33" in out
    assert mod.find_flashes(tmp_path / "out.mp4")[1] == []
    assert not list(tmp_path.glob("out.*.mp4"))                  # no leftover temporary files


def test_export_compares_length_with_slide_timings(run, api, deck_comments, tmp_path, clips, capsys):
    assert run(deck_comments.name, "-y").returncode == 0
    mod = load_module()
    deck = tmp_path / "comments_vo.pptx"
    expected = mod.deck_timing_s(deck)
    assert expected and expected > 10
    mod.export_video(deck, tmp_path / "out.mp4", SimpleNamespace(video_height=1080), mod.CFG,
                     fake_exporter(clips["clean"]))
    assert f"the slide timings add up to {expected:.1f} s" in capsys.readouterr().out


def test_ps1_drives_powerpoint_read_only():
    ps1 = load_module().POWERPOINT_EXPORT_PS1
    assert "Presentations.Open($Deck, -1, 0, 0)" in ps1          # read-only, no window
    assert "$pres.Saved = -1" in ps1 and "CreateVideo($Out, -1, 5" in ps1
