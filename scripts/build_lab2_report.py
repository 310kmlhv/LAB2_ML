"""Build the Lab 2 DOCX from the checked-in run metadata and figures."""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "ОТЧЁТ_ЛР2_Малахова.docx"
FIGURES = ROOT / "report_figures"
ORDER = ["baseline", "num_envs_1024", "box_target_strong", "qpos_strong", "box_target_zero"]
NAMES_RU = {
    "baseline": "Базовый запуск",
    "num_envs_1024": "num_envs = 1024",
    "box_target_strong": "box_target = 40",
    "qpos_strong": "robot_target_qpos = 30",
    "box_target_zero": "box_target = 0",
}


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=90, bottom=80, end=90) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_run_font(run, name="Times New Roman", size=12, bold=None, color=None, italic=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    run.append(r_pr)
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(text_node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_page_number(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instr, separate, text, end])
    set_run_font(run, size=9, color=(90, 90, 90))


def add_body(doc, text="", bold_prefix=None, italic=False):
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.keep_together = True
    if bold_prefix and text.startswith(bold_prefix):
        r = p.add_run(bold_prefix)
        set_run_font(r, bold=True)
        r = p.add_run(text[len(bold_prefix):])
        set_run_font(r, italic=italic)
    else:
        r = p.add_run(text)
        set_run_font(r, italic=italic)
    return p


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size=15 if level == 1 else 13, bold=True, color=(23, 43, 77))
    return p


def add_bullet(doc, label, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(label)
    set_run_font(r, bold=True)
    r = p.add_run(text)
    set_run_font(r)
    return p


def add_code(doc, code):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.35)
    p.paragraph_format.right_indent = Cm(0.25)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_together = True
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), "F2F4F7")
    pPr.append(shd)
    r = p.add_run(code)
    set_run_font(r, name="Consolas", size=9, color=(45, 55, 72))
    return p


def add_table(doc, headers, rows, widths_cm, numeric_cols=()):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.style = "Table Grid"
    set_repeat_table_header(table.rows[0])
    for j, text in enumerate(headers):
        cell = table.rows[0].cells[j]
        cell.width = Cm(widths_cm[j])
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_shading(cell, "1F4E78")
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(text)
        set_run_font(r, size=9, bold=True, color=(255, 255, 255))
    for i, row in enumerate(rows):
        cells = table.add_row().cells
        for j, text in enumerate(row):
            cell = cells[j]
            cell.width = Cm(widths_cm[j])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER if j in numeric_cols else WD_CELL_VERTICAL_ALIGNMENT.TOP
            set_cell_margins(cell)
            if i % 2:
                set_cell_shading(cell, "F3F6F9")
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in numeric_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_together = True
            r = p.add_run(str(text))
            set_run_font(r, size=8.5)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    return table


def load_runs():
    result = {}
    for name in ORDER:
        p = ROOT / "logs" / name / "experiment_metadata.json"
        result[name] = json.loads(p.read_text(encoding="utf-8"))
    return result


def build():
    runs = load_runs()
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.widow_control = True
    for name, size in (("Title", 18), ("Heading 1", 15), ("Heading 2", 13)):
        style = doc.styles[name]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor(23, 43, 77)
    for border in doc.styles["Title"].element.xpath("./w:pPr/w:pBdr/w:bottom"):
        border.set(qn("w:val"), "nil")
    add_page_number(section.footer.paragraphs[0])

    # Cover
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("МГТУ «СТАНКИН»")
    set_run_font(r, size=14, bold=True)
    for _ in range(4):
        doc.add_paragraph()
    p = doc.add_paragraph(style="Title")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Лабораторная работа № 2")
    set_run_font(r, size=18, bold=True)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(10)
    r = p.add_run("Настройка PPO-обучения и эксперименты в PandaPickCube")
    set_run_font(r, size=14, bold=True)
    for _ in range(3):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for line in ["Выполнила: Малахова Ксения Витальевна", "Email: kmlhv310@yandex.ru", "Группа: не указана"]:
        r = p.add_run(line + "\n")
        set_run_font(r, size=12)
    for _ in range(4):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Москва, 2026")
    set_run_font(r, size=12)
    doc.add_page_break()

    add_heading(doc, "Цель и условия эксперимента")
    add_body(doc, "Цель работы — показать, как конфигурация задаёт сбор взаимодействий и PPO-обновления в задаче Physical AI, затем сравнить влияние числа параллельных сред и весов награды на реальное поведение политики PandaPickCube.")
    p = add_body(doc, "Проект основан на учебном Practice_1 курса Яндекс Практикума. Среда: PandaPickCube; наблюдение содержит 66 признаков, политика выдаёт 8 управляющих значений. Обучение проводилось в Google Colab на T4 GPU. Версии экспериментального окружения: MuJoCo Playground v0.0.5, RSL-RL 3.3.0, JAX/JAXLIB 0.6.2 с CUDA 12.")
    p = add_body(doc, "Для каждого обучения использованы seed=1, 1001 итерация, 24 шага на каждую параллельную среду за итерацию и сохранение checkpoint каждые 50 итераций. Политика оценивалась детерминированно на 10 одинаковых эпизодах с seed 42–51. Успехом считалось расстояние куба до целевой позиции меньше 0,05 м; захват фиксировался отдельно, если куб поднимался выше 0,20 м.")

    add_heading(doc, "Ответы на 8 пунктов задания ЭОС")
    add_heading(doc, "1. Три группы параметров обучения", level=2)
    add_table(doc, ["Группа", "Что меняет", "Примеры в проекте"], [
        ["Сбор данных и среда", "Какие взаимодействия получает агент и сколько траекторий собирается параллельно", "num_envs, episode_length, наблюдения среды"],
        ["Алгоритм и обновление политики", "Как PPO строит и оптимизирует policy/value функции", "learning_rate, max_iters, gamma, clip_param, actor/critic hidden dims"],
        ["Задача и reward shaping", "Какие действия и состояния получают больший/меньший сигнал награды", "gripper_box, box_target, robot_target_qpos, no_floor_collision"],
    ], [3.0, 6.4, 7.6])
    add_body(doc, "Эти группы воздействуют на разные части цикла. Параметры среды меняют собранные переходы; алгоритмические параметры меняют обновление policy; reward-компоненты меняют целевую функцию, по которой PPO оценивает действия.")

    add_heading(doc, "2. Почему data-centric поведение задаётся конфигурацией", level=2)
    add_body(doc, "В data-centric подходе желаемое поведение получают через данные взаимодействий и сигнал цели, а не через вручную написанное правило вроде «если рука рядом с кубом — закрыть захват». В этом проекте конфигурация задаёт масштаб сбора, PPO-гиперпараметры и веса компонент награды; `train.py` создаёт среду и алгоритм из этих значений. Меняя `box_target` или `robot_target_qpos`, инженер меняет приоритет опыта для PPO, затем собирает новые rollout’ы и обучает новую политику. Код среды по-прежнему описывает физику, наблюдения, действия и формулу reward; обученная политика усваивает стратегию из опыта.")

    add_heading(doc, "3. Метод обучения PandaPickCube и признаки PPO", level=2)
    add_body(doc, "Используется PPO (Proximal Policy Optimization), on-policy actor–critic алгоритм. В `train.py` импортируется `OnPolicyRunner`; конфигурация содержит `algorithm.class_name=PPO`, `clip_param=0.2`, `gamma=0.99`, `lam=0.95`, `num_learning_epochs=5`, `num_mini_batches=4`, `desired_kl=0.01`. Затем вызывается `runner.learn(num_learning_iterations=args.max_iters, ...)`. Наличие actor и critic сетей, rollout-сбора до обновления, surrogate objective и clipping подтверждают PPO-цикл. Инференс загружает checkpoint той же политики и использует `act_inference`.")

    add_heading(doc, "4. Связь конфигурации с data pipeline", level=2)
    add_body(doc, "Изменение параметра перед запуском `train.py` — точка управления потоком данных и обновления модели: (1) конфиг задаёт среду/reward/PPO; (2) среда генерирует переходы и rollout; (3) PPO вычисляет returns/advantages и обновляет actor/critic; (4) логгер сохраняет конфиг, reward/loss и checkpoint; (5) `inference.py` оценивает сохранённую policy на фиксированных эпизодах. После изменения конфигурации старые rollout’ы уже не соответствуют новой постановке, поэтому для сравнения запускается новое обучение и фиксируются новый `config.json`, события и checkpoint.")

    add_heading(doc, "5. Таблица параметров и значений", level=2)
    add_table(doc, ["Параметр", "Где найден / значение", "Компонент RL-цикла", "Назначение"], [
        ["num_envs", "CLI `--num_envs`; default 4096 на CUDA; фактически 2048 baseline, 1024 в сравнении", "Параллельная среда и сбор rollout", "Число одновременно симулируемых экземпляров PandaPickCube"],
        ["learning_rate", "`config.json`: 0.0003; adaptive schedule", "Оптимизатор policy/value обновления", "Шаг градиентного обновления PPO; в baseline лог показал 1e-5 на последней итерации после adaptive schedule"],
        ["max_iters", "CLI `--max_iters`; default 1001; все обучения — 1001", "Внешний цикл PPO", "Число rollout/update итераций обучения"],
        ["gripper_box", "Reward scale среды: 4.0 по умолчанию", "Расчёт награды среды", "Вес сигнала `gripper_box` в скалярной награде за взаимодействие с кубом"],
    ], [2.4, 4.6, 4.0, 6.0])
    add_body(doc, "В конфиге PPO указано `num_steps_per_env=24`: один update собирает 24×num_envs переходов. Для baseline это 49 152 перехода на update и 49 201 152 за 1001 update; для num_envs=1024 — 24 576 за update и 24 600 576 за обучение.")

    add_heading(doc, "6. К какому участку цикла относится каждый параметр", level=2)
    add_body(doc, "`num_envs` определяет параллельный сбор переходов в среде. `learning_rate` применяется оптимизатором при PPO-обновлении policy/value. `max_iters` задаёт число повторов цикла rollout → оценка → update. `gripper_box` участвует раньше: среда рассчитывает компоненту награды после действия агента; PPO использует этот reward при вычислении returns и преимуществ.")

    add_heading(doc, "7. Передача num_envs и max_iters в train.py", level=2)
    add_body(doc, "Оба значения задаются аргументами командной строки до старта процесса. Воспроизводимый пример для сравнения масштаба:")
    add_code(doc, "python train.py --exp_name num_envs_1024 --num_envs 1024 --max_iters 1001 --device cuda:0 --save_interval 50")

    add_heading(doc, "8. Переопределение веса reward-компоненты", level=2)
    add_body(doc, "В `train.py` после получения `env_cfg` меняется элемент `env_cfg.reward_config.scales` внутри `env_cfg.unlocked()`, до вызова `registry.load`. Добавленные CLI-флаги `--box_target` и `--robot_target_qpos` позволяют проверить это без ручного редактирования исходного конфига:")
    add_code(doc, "python train.py --exp_name box_target_strong --num_envs 2048 --max_iters 1001 --device cuda:0 --save_interval 50 --box_target 40.0")
    add_body(doc, "Тот же механизм в Python: `with env_cfg.unlocked(): env_cfg.reward_config.scales['gripper_box'] = 6.0`. После назначения веса создаётся среда `registry.load(ENV_NAME, config=env_cfg)`, поэтому новый scale используется именно при следующем обучении. По умолчанию `gripper_box=4.0`.")

    add_heading(doc, "Эксперименты и результаты")
    add_body(doc, "Training reward — последнее скользящее среднее по эпизодам обучения; evaluation mean_reward — средняя сумма наград ровно на 10 фиксированных эпизодах. Это разные измерения. SR — доля успешных эпизодов по порогу 0,05 м. Время включает train loop, но не первичную настройку Colab и отдельный inference.")
    rows = []
    baseline_mean = runs["baseline"]["eval_mean_reward"]
    for name in ORDER:
        data = runs[name]
        delta = data["eval_mean_reward"] - baseline_mean
        pct = delta / baseline_mean * 100
        change = {
            "baseline": "default, num_envs=2048",
            "num_envs_1024": "num_envs: 2048 → 1024",
            "box_target_strong": "box_target: 8 → 40",
            "qpos_strong": "robot_target_qpos: 0.3 → 30",
            "box_target_zero": "box_target: 8 → 0",
        }[name]
        delta_text = "—" if name == "baseline" else f"{delta:+.2f} ({pct:+.1f}%)"
        rows.append([name, change, f"{data['training_seconds']/60:.1f}", f"{data['final_training_mean_reward']:.2f}", f"{data['eval_mean_reward']:.2f}", "0/10", delta_text])
    add_table(doc, ["Опыт", "Изменение", "Train, мин", "Train reward", "Eval mean", "SR", "Δ eval к baseline"], rows, [2.3, 3.3, 1.7, 2.2, 2.0, 1.2, 3.8], numeric_cols=(2, 3, 4, 5, 6))

    add_heading(doc, "Команды запусков", level=2)
    for name in ORDER:
        add_body(doc, NAMES_RU[name], bold_prefix=NAMES_RU[name])
        add_code(doc, runs[name]["command"])
    add_body(doc, "Команда оценки для каждого checkpoint имела одинаковую структуру (своё имя опыта подставлялось в оба пути):")
    add_code(doc, "MUJOCO_GL=egl python inference.py --checkpoint logs/<exp_name>/model_1000.pt --episodes 10 --record logs/<exp_name>/inference_10ep.mp4 --device cuda:0")

    add_heading(doc, "Кривые обучения")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(FIGURES / "training_mean_reward.png"), width=Cm(16.2))
    p = doc.add_paragraph("Рисунок 1. Training mean reward по TensorBoard логам; тонкая линия — исходные значения, тёмная — скользящее среднее за 25 итераций. У каждой панели собственная шкала Y, поэтому значения сравниваются внутри эксперимента, а не по высоте разных панелей.")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_together = True
    for r in p.runs:
        set_run_font(r, size=9, italic=True, color=(80, 80, 80))

    add_heading(doc, "Оценка на десяти эпизодах")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(FIGURES / "evaluation_episodes.png"), width=Cm(16.2))
    p = doc.add_paragraph("Рисунок 2. Суммарная награда по эпизодам 1–10. Горизонтальные линии показывают mean_reward каждого опыта; все политики получили 0/10 успешных переносов.")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_together = True
    for r in p.runs:
        set_run_font(r, size=9, italic=True, color=(80, 80, 80))

    add_heading(doc, "Наблюдаемое поведение и интерпретация")
    add_bullet(doc, "Baseline. ", "mean_reward=698.40 при SR=0/10; захвата нет. Конечное расстояние до цели в десяти эпизодах — 0.228–0.436 м, при пороге 0.05 м.")
    add_bullet(doc, "Масштаб. ", "Сокращение num_envs вдвое уменьшило eval mean_reward на 30.6% и не изменило SR (0/10). За те же 1001 итерацию было собрано вдвое меньше переходов.")
    add_bullet(doc, "Усиление box_target. ", "Training reward вырос до 1001.65, однако eval mean_reward оказался на 6.4% ниже baseline, а SR остался нулевым. Увеличение одного shaped reward не обеспечило захват и перенос.")
    add_bullet(doc, "Усиление robot_target_qpos. ", "Training reward вырос до 4546.73, но eval mean_reward упал до 106.89 (−84.7% к baseline), SR=0/10. Высокий training reward здесь отражает изменение масштаба/приоритета награды, а не решение задачи.")
    add_bullet(doc, "Обнуление box_target. ", "Eval mean_reward=702.29, почти как baseline (+0.6%), SR=0/10. Предсказанный нулевой SR наблюдается, но baseline также не добился успеха; данные не доказывают, что обнуление box_target снизило SR.")
    add_body(doc, "Во всех пяти вариантах число успешных эпизодов равно нулю. Поэтому в этом наборе нельзя ранжировать политики по способности выполнить pick-and-place: ни одна не показала успешный перенос. Разница между суммарной наградой и SR естественна: shaped reward складывает частичные сигналы за ход обучения, тогда как SR — бинарный критерий конечной позиции. Смена весов делает суммарный reward между конфигами ещё менее сопоставимым. Для утверждения о причинном эффекте нужны более сильный baseline, больше eval эпизодов и несколько независимых seed обучения.")

    add_heading(doc, "Выводы")
    add_body(doc, "В работе выполнены пять контролируемых PPO-обучений по 1001 итерации и отдельная детерминированная оценка каждого checkpoint на 10 одинаковых seed-эпизодах. Сохранены runner-конфиги, TensorBoard events, периодические checkpoint’ы, итоговые модели и видео. Изменение `robot_target_qpos` сильнее всего повлияло на масштаб training reward и ухудшило eval reward; увеличение `box_target` подняло shaped reward, но не привело к успеху; num_envs=1024 снизил eval mean относительно baseline; box_target=0 дал mean, близкий к baseline. Во всех вариантах SR остался 0/10, поэтому главным результатом является различие сигналов награды и бинарного успеха, а не успешное обучение манипуляции.")

    add_heading(doc, "Структура артефактов и Git")
    add_body(doc, "Каждая папка `logs/<exp_name>/` содержит `config.json`, `experiment_metadata.json`, TensorBoard event files, checkpoint’ы `model_0.pt`…`model_1000.pt` и `inference_10ep.mp4`. Рисунки сохранены в `report_figures/`; код построения — `scripts/plot_lab2_results.py`.")
    p = add_body(doc, "Публичный репозиторий проекта: ")
    add_hyperlink(p, "github.com/310kmlhv/LAB2_ML", "https://github.com/310kmlhv/LAB2_ML")
    add_body(doc, "Локальная версия RSL-RL 3.x требует совместимого формата конфигурации и именованных TensorDict-наблюдений; это отражено в `config.py` и адаптере `compat_rsl_rl3.py`. Среда обучения — отдельная от Яндекс Практикума сессия Google Colab T4; страница курса не запускала обучение.")

    add_heading(doc, "Источники")
    refs = [
        ("ЭОС СТАНКИН, Лабораторная работа № 2", "https://edu.stankin.ru/mod/assign/view.php?id=464693"),
        ("Яндекс Практикум, Архитектура решений → Практика 2", "https://practicum.yandex.ru/learn/ap-physicalai-st/courses/c74d0814-5b1a-4f39-8f40-31145bfae2fd/sprints/1090565/topics/cb110426-afd4-4f2f-8e8d-fefe248a70fd/lessons/1dbe32dc-7009-4905-9b83-acbd6cdcba7c/"),
        ("Учебный проект Practice_1 в SourceCraft", "https://git.sourcecraft.dev/practicum/ap-physicalai-1"),
        ("MuJoCo Playground, tag v0.0.5", "https://github.com/google-deepmind/mujoco_playground/tree/v0.0.5"),
        ("RSL-RL, PPO", "https://github.com/leggedrobotics/rsl_rl"),
    ]
    for label, url in refs:
        p = doc.add_paragraph(style="List Number")
        add_hyperlink(p, label, url)
        for r in p.runs:
            set_run_font(r, size=10)

    doc.core_properties.title = "Лабораторная работа № 2 — PandaPickCube"
    doc.core_properties.subject = "Параметры PPO и анализ пяти экспериментов"
    doc.core_properties.author = "Малахова Ксения Витальевна"
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
