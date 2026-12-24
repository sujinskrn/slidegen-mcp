"""OOXML animation builder (p:timing) — entrance, exit, emphasis without PowerPoint."""

from __future__ import annotations

from typing import Any

from slidegen_mcp.ooxml.namespaces import qn, remove_children, sub_el

SUPPORTED_EFFECTS = {
    "fade_in": ("entr", "fade"),
    "appear": ("entr", "appear"),
    "fly_in": ("entr", "fly"),
    "wipe_in": ("entr", "wipe"),
    "zoom_in": ("entr", "zoom"),
    "fade_out": ("exit", "fade"),
    "disappear": ("exit", "disappear"),
    "pulse": ("emph", "pulse"),
}


def clear_animations(slide: Any) -> int:
    sld = slide._element
    existing = sld.findall(qn("p:timing"))
    remove_children(sld, "p:timing")
    return len(existing)


def add_animation(
    slide: Any,
    shape: Any,
    effect: str = "fade_in",
    *,
    duration_ms: int = 500,
    delay_ms: int = 0,
    trigger: str = "on_click",
) -> dict[str, Any]:
    """Append an OOXML entrance/exit/emphasis animation to a slide's p:timing tree."""
    eff = effect.strip().lower()
    if eff not in SUPPORTED_EFFECTS:
        raise ValueError(
            f"Unsupported animation {effect!r}. Choose from {sorted(SUPPORTED_EFFECTS)}."
        )

    preset_class, kind = SUPPORTED_EFFECTS[eff]
    spid = str(shape.shape_id)
    sld = slide._element
    timing = sld.find(qn("p:timing"))
    if timing is None:
        timing = sub_el(sld, "p:timing")
        tn_lst = sub_el(timing, "p:tnLst")
        par_root = sub_el(tn_lst, "p:par")
        ctn_root = sub_el(
            par_root, "p:cTn", id="1", dur="indefinite", restart="never", nodeType="tmRoot"
        )
        child_lst = sub_el(ctn_root, "p:childTnLst")
        seq = sub_el(child_lst, "p:seq", concurrent="1", nextAc="seek")
        seq_ctn = sub_el(seq, "p:cTn", id="2", dur="indefinite", nodeType="mainSeq")
        sub_el(seq_ctn, "p:childTnLst")
        prev_l = sub_el(seq, "p:prevCondLst")
        prev_c = sub_el(prev_l, "p:cond", evt="onPrev", delay="0")
        sub_el(sub_el(prev_c, "p:tgtEl"), "p:sldTgt")
        next_l = sub_el(seq, "p:nextCondLst")
        next_c = sub_el(next_l, "p:cond", evt="onNext", delay="0")
        sub_el(sub_el(next_c, "p:tgtEl"), "p:sldTgt")

    # Find mainSeq childTnLst and next available id
    all_ids = [int(el.get("id")) for el in timing.iter() if el.get("id", "").isdigit()]
    next_id = max(all_ids, default=2) + 1

    main_seq_children = timing.find(f".//{qn('p:cTn')}[@nodeType='mainSeq']/{qn('p:childTnLst')}")
    node_type = (
        "clickEffect"
        if trigger == "on_click"
        else "withEffect"
        if trigger == "with_previous"
        else "afterEffect"
    )

    par1 = sub_el(main_seq_children, "p:par")
    ctn1 = sub_el(par1, "p:cTn", id=str(next_id), fill="hold")
    st1 = sub_el(ctn1, "p:stCondLst")
    sub_el(st1, "p:cond", delay=str(max(0, delay_ms)))
    ch1 = sub_el(ctn1, "p:childTnLst")

    par2 = sub_el(ch1, "p:par")
    ctn2 = sub_el(par2, "p:cTn", id=str(next_id + 1), fill="hold")
    st2 = sub_el(ctn2, "p:stCondLst")
    sub_el(st2, "p:cond", delay="0")
    ch2 = sub_el(ctn2, "p:childTnLst")

    par3 = sub_el(ch2, "p:par")
    preset_id = {
        "appear": "1",
        "fade": "10",
        "fly": "2",
        "wipe": "22",
        "zoom": "23",
        "disappear": "1",
        "pulse": "26",
    }.get(kind, "10")
    ctn3 = sub_el(
        par3,
        "p:cTn",
        id=str(next_id + 2),
        presetID=preset_id,
        presetClass=preset_class,
        presetSubtype="0",
        fill="hold",
        nodeType=node_type,
    )
    st3 = sub_el(ctn3, "p:stCondLst")
    sub_el(st3, "p:cond", delay="0")
    ch3 = sub_el(ctn3, "p:childTnLst")

    if kind in ("appear", "disappear"):
        set_el = sub_el(ch3, "p:set")
        cbn = sub_el(set_el, "p:cBhvr")
        sub_el(sub_el(cbn, "p:cTn", id=str(next_id + 3), dur="1", fill="hold"), "p:stCondLst")
        sub_el(sub_el(cbn, "p:tgtEl"), "p:spTgt", spid=spid)
        sub_el(sub_el(cbn, "p:attrNameLst"), "p:attrName").text = "style.visibility"
        val_el = sub_el(set_el, "p:to")
        sub_el(val_el, "p:strVal", val="visible" if kind == "appear" else "hidden")
    else:
        anim = sub_el(
            ch3,
            "p:animEffect",
            transition="out" if preset_class == "exit" else "in",
            filter="fade" if kind in ("fade", "pulse") else kind,
        )
        cbn = sub_el(anim, "p:cBhvr")
        sub_el(cbn, "p:cTn", id=str(next_id + 3), dur=str(max(1, duration_ms)))
        sub_el(sub_el(cbn, "p:tgtEl"), "p:spTgt", spid=spid)

    return {
        "shape_id": shape.shape_id,
        "effect": eff,
        "preset_class": preset_class,
        "duration_ms": duration_ms,
        "delay_ms": delay_ms,
        "trigger": trigger,
    }


def list_animations(slide: Any) -> list[dict[str, Any]]:
    sld = slide._element
    timing = sld.find(qn("p:timing"))
    if timing is None:
        return []
    out: list[dict[str, Any]] = []
    for ctn in timing.findall(f".//{qn('p:cTn')}"):
        pclass = ctn.get("presetClass")
        if pclass:
            tgt = ctn.find(f".//{qn('p:spTgt')}")
            out.append(
                {
                    "id": ctn.get("id"),
                    "preset_class": pclass,
                    "preset_id": ctn.get("presetID"),
                    "node_type": ctn.get("nodeType"),
                    "shape_id": int(tgt.get("spid"))
                    if tgt is not None and tgt.get("spid", "").isdigit()
                    else None,
                }
            )
    return out
