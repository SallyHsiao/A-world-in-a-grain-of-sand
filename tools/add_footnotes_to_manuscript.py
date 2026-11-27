from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
PY = "/Users/imdea/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3"
INSERT_NOTE = "/Users/imdea/.codex/plugins/cache/openai-primary-runtime/documents/26.619.11828/skills/documents/scripts/insert_note.py"

SRC_DIR = Path("/Users/imdea/Desktop/工作進行中/艺术治疗-0622交")
SRC_MATCHES = sorted(
    p for p in SRC_DIR.glob("*一沙一世界*.docx") if not p.name.startswith("~$")
)
if not SRC_MATCHES:
    raise FileNotFoundError("Could not find source manuscript matching 一沙一世界*.docx")
SRC = SRC_MATCHES[0]
WORK_DIR = ROOT / "output" / "footnote_work"
MARKED = WORK_DIR / "marked.docx"
OUT = ROOT / "output" / "一沙一世界：从无常到放下——基于坛城沙画与团体对话的参与式艺术治疗创作_脚注版.docx"


NOTES = [
    (
        "公元11世纪从印度传入西藏并延续至今。",
        "Brauen, M. (1997). The Mandala: Sacred Circle in Tibetan Buddhism. Serindia Publications; Tucci, G. (1961). The Theory and Practice of the Mandala: With Special Reference to the Modern Psychology of the Subconscious. Rider; Leidy, D. P., & Thurman, R. A. F. (1997). Mandala: The Architecture of Enlightenment. Asia Society Galleries; Lopez, D. S., Jr. (1997). Religions of Tibet in Practice. Princeton University Press; Beer, R. (2003). The Handbook of Tibetan Buddhist Symbols. Serindia Publications; The Metropolitan Museum of Art. (n.d.). Mandala. Heilbrunn Timeline of Art History. https://www.metmuseum.org/toah/",
    ),
    (
        "由内向外完成这座世间繁华的缩影。",
        "Bryant, B. (1992). The Wheel of Time Sand Mandala: Visual Scripture of Tibetan Buddhism. Snow Lion Publications; Dalai Lama XIV. (1991). Kalachakra Tantra: Rite of Initiation. Wisdom Publications; Namgyal Monastery Institute of Buddhist Studies. (n.d.). Sand Mandala. https://www.namgyal.org/; Minneapolis Institute of Art. (n.d.). The Tibetan Sand Mandala: A Short History. https://new.artsmia.org/; World History Encyclopedia. (n.d.). Tibetan Sand Mandalas. https://www.worldhistory.org/",
    ),
    (
        "让流水将这份神圣祝福与平安传递到世界各个角落。",
        "Bryant, B. (1992). The Wheel of Time Sand Mandala: Visual Scripture of Tibetan Buddhism. Snow Lion Publications; Brauen, M. (1997). The Mandala: Sacred Circle in Tibetan Buddhism. Serindia Publications; Kohn, R. J. (2001). Lord of the Dance: The Mani Rimdu Festival in Tibet and Nepal. State University of New York Press; Gyatso, J. (1998). Apparitions of the Self: The Secret Autobiographies of a Tibetan Visionary. Princeton University Press.",
    ),
    (
        "促进情绪觉察、自我理解与经验整合。",
        "American Art Therapy Association. (n.d.). About art therapy. https://arttherapy.org/about-art-therapy/; British Association of Art Therapists. (n.d.). What is art therapy? https://baat.org/art-therapy/what-is-art-therapy/",
    ),
    (
        "帮助参与者释放紧张情绪、恢复控制感。",
        "Kaimal, G., Ray, K., & Muniz, J. (2016). Reduction of cortisol levels and participants' responses following art making. Art Therapy, 33(2), 74-80; Schouten, K. A., de Niet, G. J., Knipscheer, J. W., Kleber, R. J., & Hutschemaekers, G. J. M. (2015). The effectiveness of art therapy in the treatment of traumatized adults: A systematic review on art therapy and trauma. Trauma, Violence, & Abuse, 16(2), 220-228. https://doi.org/10.1177/1524838014555032",
    ),
    (
        "进入类似冥想的平静状态。",
        "Curry, N. A., & Kasser, T. (2005). Can coloring mandalas reduce anxiety? Art Therapy, 22(2), 81-85. https://doi.org/10.1080/07421656.2005.10129441; van der Vennet, R., & Serice, S. (2012). Can coloring mandalas reduce anxiety? A replication study. Art Therapy, 29(2), 87-92. https://doi.org/10.1080/07421656.2012.680047",
    ),
    (
        "帮助个体在相对安全的创作过程中表达并重新组织内在经验。",
        "Schouten, K. A., de Niet, G. J., Knipscheer, J. W., Kleber, R. J., & Hutschemaekers, G. J. M. (2015). The effectiveness of art therapy in the treatment of traumatized adults: A systematic review on art therapy and trauma. Trauma, Violence, & Abuse, 16(2), 220-228. https://doi.org/10.1177/1524838014555032; Kaimal, G., Ray, K., & Muniz, J. (2016). Reduction of cortisol levels and participants' responses following art making. Art Therapy, 33(2), 74-80.",
    ),
    (
        "心理学家荣格（Carl Jung）",
        "Jung, C. G. (1972). Mandala symbolism. In The Collected Works of C. G. Jung: Vol. 9, Part 1. The Archetypes and the Collective Unconscious (R. F. C. Hull, Trans.; 2nd ed., pp. 355-384). Princeton University Press.",
    ),
    (
        "统整前三层经验的创造层",
        "Hinz, L. D. (2020). Expressive Therapies Continuum: A Framework for Using Art in Therapy (2nd ed.). Routledge.",
    ),
    (
        "有类似于正念练习中“回到当下”的作用。",
        "Brown, K. W., & Ryan, R. M. (2003). The benefits of being present: Mindfulness and its role in psychological well-being. Journal of Personality and Social Psychology, 84(4), 822-848. https://doi.org/10.1037/0022-3514.84.4.822",
    ),
    (
        "引入集体心理赋权（Collective Psychological Empowerment）的概念",
        "Burlingame, G. M., Strauss, B., & Joyce, A. S. (2013). Change mechanisms and effectiveness of small group treatments. In M. J. Lambert (Ed.), Bergin and Garfield's Handbook of Psychotherapy and Behavior Change (6th ed., pp. 640-689). Wiley.",
    ),
    (
        "切身体会“创造、拥有、失去、乃至回归”的完整历程",
        "Sahdra, B. K., Shaver, P. R., & Brown, K. W. (2010). A scale to measure nonattachment: A Buddhist complement to Western research on attachment and adaptive functioning. Journal of Personality Assessment, 92(2), 116-127. https://doi.org/10.1080/00223890903425960; Hayes, S. C., Luoma, J. B., Bond, F. W., Masuda, A., & Lillis, J. (2006). Acceptance and commitment therapy: Model, processes and outcomes. Behaviour Research and Therapy, 44(1), 1-25. https://doi.org/10.1016/j.brat.2005.06.006; Hayes, S. C., Strosahl, K. D., & Wilson, K. G. (2012). Acceptance and Commitment Therapy: The Process and Practice of Mindful Change (2nd ed.). Guilford Press.",
    ),
    (
        "并通过他人的回应获得新的视角与情感支持。",
        "American Group Psychotherapy Association. (2007). Practice guidelines for group psychotherapy. American Group Psychotherapy Association; Corey, M. S., Corey, G., & Corey, C. (2018). Groups: Process and Practice (10th ed.). Cengage Learning; Yalom, I. D., & Leszcz, M. (2005). The Theory and Practice of Group Psychotherapy (5th ed.). Basic Books.",
    ),
    (
        "通过团体中的关系与互动进一步产生疗效：",
        "Yalom, I. D., & Leszcz, M. (2005). The Theory and Practice of Group Psychotherapy (5th ed.). Basic Books; Burlingame, G. M., McClendon, D. T., & Yang, C. (2018). Cohesion in group therapy: A meta-analysis. Psychotherapy, 55(4), 384-398. https://doi.org/10.1037/pst0000173",
    ),
    (
        "以达到治疗目的。",
        "Yalom, I. D., & Leszcz, M. (2005). The Theory and Practice of Group Psychotherapy (5th ed.). Basic Books; Corey, M. S., Corey, G., & Corey, C. (2018). Groups: Process and Practice (10th ed.). Cengage Learning.",
    ),
    (
        "并发展更成熟的情绪调节能力。",
        "Burlingame, G. M., Fuhriman, A., & Mosier, J. (2003). The differential effectiveness of group psychotherapy: A meta-analytic perspective. Group Dynamics: Theory, Research, and Practice, 7(1), 3-12. https://doi.org/10.1037/1089-2699.7.1.3; McDermut, W., Miller, I. W., & Brown, R. A. (2001). The efficacy of group psychotherapy for depression: A meta-analysis and review of the empirical research. Clinical Psychology: Science and Practice, 8(1), 98-116. https://doi.org/10.1093/clipsy.8.1.98; Cuijpers, P., van Straten, A., & Warmerdam, L. (2008). Are individual and group treatments equally effective in the treatment of depression in adults? A meta-analysis. The European Journal of Psychiatry, 22(1), 38-51. https://doi.org/10.4321/S0213-61632008000100005",
    ),
]


def append_marker_once(doc: Document, needle: str, marker: str) -> None:
    for para in doc.paragraphs:
        if needle in para.text:
            para.add_run(marker)
            return
    raise RuntimeError(f"Could not find target text: {needle}")


def main() -> None:
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(SRC, MARKED)
    doc = Document(MARKED)
    for idx, (needle, _note) in enumerate(NOTES, 1):
        append_marker_once(doc, needle, f"[[FN{idx}]]")
    doc.save(MARKED)

    current = MARKED
    for idx, (_needle, note) in enumerate(NOTES, 1):
        next_path = WORK_DIR / f"step_{idx:02d}.docx"
        subprocess.run(
            [
                PY,
                INSERT_NOTE,
                str(current),
                "--kind",
                "footnote",
                "--marker",
                f"[[FN{idx}]]",
                "--text",
                note,
                "--out",
                str(next_path),
            ],
            check=True,
        )
        current = next_path
    shutil.copy2(current, OUT)
    print(OUT)


if __name__ == "__main__":
    main()
