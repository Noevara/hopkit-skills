"""AI 短剧一集的时间线和合成：动态镜头按实际片长排、字幕对到说话段；图片镜头按配音时长排；最后拼接、烧字幕、混音。"""
from __future__ import annotations

from pathlib import Path

import dr_base as b
import dr_render as dr
import dr_story as ds
import sv_render as sr


def plan(series: ds.Series, ep_dir: Path, shots: list[ds.Shot], s: dict) -> tuple[list[str], list[dict]]:
    """检查合成需要的文件都在。返回 (缺的, 已配好的配音)。"""
    missing = []
    jobs, nov = b.tts_jobs(series, ep_dir, shots, s)
    for who in nov:
        missing.append(f"「{who}」还没选音色 → voices")
    for j in jobs:
        if not j["path"].exists():
            missing.append(f"{b.tag(j['shot'].no)}「{j['line'].say[:12]}」还没配音 → tts")
    for sh in shots:
        if sh.kind == ds.MOTION and not b.clip_path(ep_dir, sh.no).exists():
            missing.append(f"{b.tag(sh.no)} 动态镜头还没生成 → motion")
        elif sh.kind == ds.STILL and not b.key_path(ep_dir, sh.no).exists():
            missing.append(f"{b.tag(sh.no)} 还没有关键帧 → keys")
    return missing, [j for j in jobs if j["path"].exists()]


def build(series: ds.Series, ep_dir: Path, title: str, shots: list[ds.Shot], tts: list[dict], hd: bool,
          bgm: Path | None, out: Path, say=print) -> dict:
    """返回 {total, cues, warns, shots: [(镜头号, 开始, 结束)]}。"""
    ff = sr.ffmpeg_exe()
    size = dr.canvas(series.ratio, hd)
    by_line = {id(j["line"]): j for j in tts}
    warns, cues, places, parts, spans = [], [], [], [], []
    with sr.work_tmp() as tmp:
        t = 0.0
        for i, sh in enumerate(shots):
            lab = b.tag(sh.no)
            seg = tmp / f"seg{i:03d}.mp4"
            if sh.kind == ds.MOTION:
                clip = b.clip_path(ep_dir, sh.no)
                csec = sr.media_seconds(ff, clip)
                dur = csec
                if not sh.mute and dr.has_audio(ff, clip):
                    wav = tmp / f"nat{i:03d}.wav"
                    dr.to_pcm(ff, clip, wav)
                    places.append((wav, t))
                    if sh.talk:
                        sp_ = ds.speech_spans(dr.silences(ff, wav), csec)
                        groups, ok = ds.align([len(ds.clean(x.say)) for x in sh.talk], sp_)
                        if not ok:
                            warns.append(f"{lab}：说话的停顿和台词句数对不上，字幕按字数平摊，请看一遍这段字幕对不对")
                        for (a, e), x in zip(groups, sh.talk):
                            cues.append((t + a, t + e + 0.15, "Sub", x.show))
                elif sh.talk:
                    warns.append(f"{lab}：动态镜头没有声音，台词字幕按字数平摊")
                    n = sum(max(1, len(ds.clean(x.say))) for x in sh.talk)
                    a = t + dr.LEAD
                    for x in sh.talk:
                        d = (csec - dr.LEAD - dr.TAIL) * max(1, len(ds.clean(x.say))) / n
                        cues.append((a, a + d, "Sub", x.show))
                        a += d
                c = t + dr.LEAD
                for x in sh.narration:
                    j = by_line.get(id(x))
                    if not j:
                        continue
                    w = tmp / f"tts{i:03d}_{len(places)}.wav"
                    d = dr.to_pcm(ff, j["path"], w)
                    places.append((w, c))
                    cues.append((c, c + d + 0.15, "Narr", x.show))
                    c += d + dr.GAP
                if sh.narration and c - dr.GAP + dr.TAIL > t + dur:
                    dur = c - dr.GAP + dr.TAIL - t
                    warns.append(f"{lab}：旁白比画面长，最后一帧停住 {dur - csec:.1f} 秒")
                dr.clip_segment(ff, clip, csec, dur, size, seg)
            else:
                c = t + dr.LEAD
                for x in sh.lines:
                    j = by_line.get(id(x))
                    if not j:
                        continue
                    w = tmp / f"tts{i:03d}_{len(places)}.wav"
                    d = dr.to_pcm(ff, j["path"], w)
                    places.append((w, c))
                    cues.append((c, c + d + 0.15, "Narr" if x.who == ds.NARRATOR else "Sub", x.show))
                    c += d + dr.GAP
                end = c - dr.GAP + dr.TAIL if sh.lines else t + dr.STILL_MIN
                dur = max(end - t, dr.STILL_MIN, float(sh.seconds or 0))
                dr.still_segment(ff, b.key_path(ep_dir, sh.no), dur, size, seg, zoom_in=i % 2 == 0)
            # 片段实际帧数取整后的时长，免得拼接后音画慢慢错开
            real = sr.media_seconds(ff, seg)
            spans.append((sh.no, t, t + real))
            parts.append(seg)
            t += real
            say(f"  · {lab}（{sh.kind}）{real:4.1f} 秒")
        total = t
        voice = tmp / "voice.wav"
        dr.mix(places, total, voice)
        cat = tmp / "cat.mp4"
        dr.concat(ff, parts, cat)
        ass = dr.ass_text(size, cues, title, total)
        dr.final(ff, cat, voice, bgm, ass, total, out, tmp)
    srt = [(a, e, [txt]) for a, e, _, txt in sorted(cues)]
    out.with_name("字幕.srt").write_text(sr.srt_text(srt), encoding="utf-8")
    sr.poster(out, min(1.0, total / 2), out.with_suffix(".jpg"))
    return {"total": total, "cues": len(cues), "warns": warns, "shots": spans}
