from __future__ import annotations

import asyncio
import json
import os
from pathlib import Path
from typing import Any

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / "output" / "asros-transfer"
TEMPLATE = WORK / "source" / "payment-landscape-template.pptx"
BASE = WORK / "build" / "payment-landscape-empty.pptx"
OUTPUT = WORK / "build" / "pksk-asros-payment-landscape.pptx"
LOG = WORK / "build" / "mcp-build-log.json"

INK = [32, 35, 42]
WHITE = [255, 255, 255]
MUTED = [234, 235, 240]
BLUE = [50, 72, 142]
PERIWINKLE = [133, 158, 219]
PURPLE = [129, 85, 255]
ORANGE = [254, 96, 31]
CYAN = [0, 245, 255]
TEAL = [19, 181, 184]
SOFT = [217, 217, 217]
LINE = [191, 191, 191]
MUTED_TEXT = [110, 116, 137]


def inch(mm: float) -> float:
    return round(mm / 25.4, 4)


def prepare_base() -> None:
    BASE.parent.mkdir(parents=True, exist_ok=True)
    prs = Presentation(TEMPLATE)
    slide_ids = prs.slides._sldIdLst
    for slide_id in list(slide_ids):
        relationship_id = slide_id.rId
        prs.part.drop_rel(relationship_id)
        slide_ids.remove(slide_id)
    prs.save(BASE)


class Builder:
    def __init__(self, session: ClientSession) -> None:
        self.session = session
        self.presentation_id = "asros"
        self.log: list[dict[str, Any]] = []

    async def call(self, name: str, arguments: dict[str, Any]) -> Any:
        result = await self.session.call_tool(name, arguments)
        entry = {"tool": name, "arguments": arguments, "is_error": bool(result.isError)}
        texts = [block.text for block in result.content if getattr(block, "type", None) == "text"]
        entry["result"] = texts
        self.log.append(entry)
        if result.isError:
            raise RuntimeError(f"MCP tool {name} failed: {texts}")
        if texts:
            try:
                payload = json.loads(texts[0])
            except json.JSONDecodeError:
                payload = texts[0]
            if isinstance(payload, dict) and payload.get("error"):
                raise RuntimeError(f"MCP tool {name} failed: {payload['error']}")
            return payload
        return None

    async def shape(
        self,
        slide: int,
        kind: str,
        x: float,
        y: float,
        w: float,
        h: float,
        fill: list[int],
        line: list[int] | None = None,
        line_width: float | None = None,
    ) -> None:
        await self.call(
            "add_shape",
            {
                "slide_index": slide,
                "shape_type": kind,
                "left": inch(x),
                "top": inch(y),
                "width": inch(w),
                "height": inch(h),
                "fill_color": fill,
                "line_color": line or fill,
                "line_width": line_width or 0.1,
                "presentation_id": self.presentation_id,
            },
        )

    async def text(
        self,
        slide: int,
        text: str,
        x: float,
        y: float,
        w: float,
        h: float,
        size: int = 14,
        font: str = "Inter",
        color: list[int] = INK,
        bold: bool = False,
        align: str = "left",
        valign: str = "top",
    ) -> None:
        await self.call(
            "manage_text",
            {
                "slide_index": slide,
                "operation": "add",
                "left": inch(x),
                "top": inch(y),
                "width": inch(w),
                "height": inch(h),
                "text": text,
                "font_size": size,
                "font_name": font,
                "bold": bold,
                "color": color,
                "alignment": align,
                "vertical_alignment": valign,
                "auto_fit": True,
                "min_font_size": 10,
                "presentation_id": self.presentation_id,
            },
        )

    async def card(
        self,
        slide: int,
        x: float,
        y: float,
        w: float,
        h: float,
        title: str,
        body: str,
        fill: list[int] = WHITE,
        title_color: list[int] = INK,
        body_color: list[int] = INK,
        accent: str | None = None,
        title_size: int = 18,
    ) -> None:
        await self.shape(slide, "rounded_rectangle", x, y, w, h, fill, LINE, 0.5)
        if accent:
            await self.text(slide, accent, x + 7.5, y + 6.0, 14, 9, 16, "JetBrains Mono", title_color, True)
            title_y = y + 17
        else:
            title_y = y + 8
        title_height = 23 if len(title) > 20 else 15
        body_y = title_y + title_height + 3
        await self.text(slide, title, x + 7.5, title_y, w - 15, title_height, title_size, "Actay Wide Bd", title_color, True)
        await self.text(slide, body, x + 7.5, body_y, w - 15, h - (body_y - y) - 7, 13, "Inter", body_color)

    async def header_title(self, slide: int, title: str, size: int = 24) -> None:
        actual_size = 22 if len(title) > 45 else size
        await self.text(slide, title, 76, 4.7, 200, 16.5, actual_size, "Actay Wide Bd", INK, True, "left", "middle")

    async def footer_number(self, slide: int, number: int, dark: bool = False) -> None:
        fill = WHITE if dark else MUTED
        color = INK
        await self.shape(slide, "rounded_rectangle", 303.5, 180.1, 19.9, 7.1, fill, fill)
        await self.text(slide, f"{number:02d}", 303.5, 179.9, 19.9, 7.5, 11, "JetBrains Mono", color, False, "center", "middle")

    async def standard_slide(self, title: str, background: list[int] = WHITE) -> int:
        response = await self.call(
            "add_slide",
            {"layout_index": 0, "presentation_id": self.presentation_id},
        )
        index = int(response["slide_index"])
        if background != WHITE:
            await self.shape(index, "rectangle", 0, 22.1, 338.67, 168.4, background, background)
        await self.header_title(index, title)
        await self.footer_number(index, index + 1, background == INK)
        return index

    async def build(self) -> None:
        await self.call(
            "create_presentation_from_template",
            {"template_path": str(BASE), "id": self.presentation_id},
        )

        # 1 — cover
        s = await self.standard_slide("", BLUE)
        await self.shape(s, "rectangle", 0, 0, 338.67, 190.5, BLUE, BLUE)
        await self.text(s, "Банк России", 15.3, 8, 60, 9, 15, "Inter", WHITE)
        await self.text(s, "КОНЦЕПЦИЯ ПЛАТФОРМЫ\nКОММЕРЧЕСКИХ\nСМАРТ-КОНТРАКТОВ", 41.4, 55, 235, 54, 36, "Actay Wide Bd", WHITE, True)
        await self.shape(s, "rounded_rectangle", 41.4, 139, 84, 13.9, ORANGE, ORANGE)
        await self.text(s, "Кананович Евгений", 44, 140.5, 79, 10, 14, "JetBrains Mono", WHITE, False, "center", "middle")
        await self.shape(s, "rounded_rectangle", 122, 139, 55, 13.9, CYAN, CYAN)
        await self.text(s, "2026", 124, 140.5, 51, 10, 14, "JetBrains Mono", BLUE, True, "center", "middle")

        # 2 — prerequisites
        s = await self.standard_slide("Предпосылки создания ПКСК", MUTED)
        cards = [
            ("01", "Запрос рынка", "Участники заинтересованы в смарт-контрактах для операций с цифровыми рублями.", PURPLE),
            ("02", "Ограниченная разработка", "Единственный разработчик смарт-контрактов на ПлЦР сегодня — Банк России.", INK),
            ("03", "Базовые сценарии", "Реализованы регулярные и разовые переводы; требуется расширение линейки сервисов.", ORANGE),
        ]
        for i, (num, title, body, fill) in enumerate(cards):
            tc = WHITE if fill != WHITE else INK
            await self.card(s, 15.3 + i * 104.55, 42, 99, 84, title, body, fill, tc, tc, num)
        await self.text(s, "ЦЕЛИ РАЗРАБОТКИ", 15.3, 136, 48, 8, 12, "JetBrains Mono", PURPLE, True)
        await self.shape(s, "rounded_rectangle", 15.3, 147, 149, 14, PURPLE, PURPLE)
        await self.text(s, "Инновационные сервисы на базе ПлЦР", 21, 149, 137, 10, 14, "Inter", WHITE, True, "center", "middle")
        await self.shape(s, "rounded_rectangle", 172, 147, 151.4, 14, TEAL, TEAL)
        await self.text(s, "Участие рынка в создании смарт-контрактов", 178, 149, 139, 10, 14, "Inter", WHITE, True, "center", "middle")

        # 3 — architecture
        s = await self.standard_slide("Архитектура платформы коммерческих смарт-контрактов", MUTED)
        await self.card(s, 15.3, 40, 89, 128, "Принцип", "ПКСК создаётся как отдельный компонент ПлЦР. Это позволяет подключить внешних разработчиков и поставщиков данных.", WHITE, INK, INK, "01", 20)
        nodes = [
            (115, 44, 84, 26, "Разработчик", "создание и тестирование", PURPLE),
            (225, 44, 84, 26, "Витрина ПКСК", "описание и выбор", TEAL),
            (225, 93, 84, 30, "ПКСК", "защищённое исполнение", ORANGE),
            (225, 141, 84, 24, "ПлЦР", "процессинг операций", BLUE),
            (115, 103, 84, 32, "Внешние данные", "защищённые источники", WHITE),
        ]
        for x, y, w, h, title, body, fill in nodes:
            tc = WHITE if fill in (PURPLE, TEAL, ORANGE, BLUE) else INK
            await self.shape(s, "rounded_rectangle", x, y, w, h, fill, LINE, 0.5)
            await self.text(s, title, x + 5, y + 4, w - 10, 9, 15, "Actay Wide Bd", tc, True)
            await self.text(s, body, x + 5, y + 14, w - 10, h - 16, 11, "Inter", tc)
        await self.shape(s, "rectangle", 199, 56.5, 26, 1.2, PERIWINKLE, PERIWINKLE)
        await self.shape(s, "rectangle", 266.4, 70, 1.2, 23, PERIWINKLE, PERIWINKLE)
        await self.shape(s, "rectangle", 199, 113, 26, 1.2, PERIWINKLE, PERIWINKLE)
        await self.shape(s, "rectangle", 266.4, 123, 1.2, 18, PERIWINKLE, PERIWINKLE)

        # 4 — operator
        s = await self.standard_slide("Оператор платформы коммерческих смарт-контрактов", INK)
        operator_cards = [
            ("01", "Подключение", "Разработчики и доверенные поставщики внешних данных; технические требования и правила обмена.", PURPLE),
            ("02", "Проверка", "Контроль соответствия законодательству, заявленной бизнес-логике и требованиям информационной безопасности.", INK),
            ("03", "Эксплуатация", "Мониторинг инфраструктуры, реагирование на инциденты и обеспечение показателей назначения.", INK),
        ]
        for i, (num, title, body, fill) in enumerate(operator_cards):
            await self.card(s, 15.3 + i * 104.55, 42, 99, 118, title, body, fill, WHITE, WHITE, num)

        # 5 — developers and auditors
        s = await self.standard_slide("Разработчики и проверяющие организации")
        await self.card(s, 15.3, 40, 147.7, 128, "Разработчики", "Юридические лица, соответствующие требованиям оператора, включая банки.\n\n• описание логики\n• разработка и новые версии\n• устранение уязвимостей кода\n• исправление дефектов бизнес-логики", PURPLE, WHITE, WHITE, "01", 24)
        await self.card(s, 171.7, 40, 151.6, 128, "Проверяющие организации", "Банк России разработает методику проверок, определит ответственных, порядок проведения и инструменты. Целесообразность привлечения независимых организаций будет дополнительно оценена.", WHITE, INK, INK, "02", 24)

        # 6 — security
        s = await self.standard_slide("Безопасность смарт-контрактов", MUTED)
        rows = [
            ("01", "Проверка до публикации", "Соответствие заявленной бизнес-логике и требованиям ИБ.", PURPLE),
            ("02", "Автоматизация", "Автоматизированная проверка и последующий анализ результатов оператором.", TEAL),
            ("03", "Прозрачность", "Раскрытие описания, параметров, условий использования и внешних источников данных.", ORANGE),
            ("04", "Жизненный цикл", "Контроль целостности и версий; обязательное тестирование обновлений.", BLUE),
        ]
        for i, (num, title, body, accent) in enumerate(rows):
            y = 38.5 + i * 34.9
            await self.shape(s, "rounded_rectangle", 15.3, y, 308.1, 30.7, WHITE, WHITE)
            await self.shape(s, "rounded_rectangle", 15.3, y, 66.4, 30.7, accent, accent)
            await self.text(s, num, 21, y + 6, 14, 9, 16, "JetBrains Mono", WHITE, True)
            await self.text(s, title, 38, y + 5, 38, 18, 16, "Actay Wide Bd", WHITE, True)
            await self.text(s, body, 91, y + 6, 222, 20, 13, "Inter", INK)

        # 7 — data providers/users
        s = await self.standard_slide("Поставщики внешних данных и пользователи ПКСК")
        await self.card(s, 15.3, 40, 147.7, 128, "Доверенные поставщики", "Три вида источников:\n\n01  Государственные информационные системы\n02  Коммерческие информационные системы\n03  Открытые источники информации", WHITE, INK, INK, "01", 24)
        await self.card(s, 171.7, 40, 151.6, 128, "Пользователи ПКСК", "Физические и юридические лица получают доступ через интерфейсы финансовых организаций. Банки становятся единой точкой входа и обеспечивают сервисы последней мили и защищённое взаимодействие с ПКСК.", TEAL, WHITE, WHITE, "02", 24)

        # 8 — monetization
        s = await self.standard_slide("Варианты монетизации на ПКСК", MUTED)
        await self.text(s, "Инструменты монетизации стимулируют создание смарт-контрактов и развитие доверенных источников данных.", 15.3, 29, 260, 10, 15, "Inter", INK)
        await self.card(s, 15.3, 47, 147.7, 112, "Для разработчика", "Комиссия за использование созданного им смарт-контракта.", PURPLE, WHITE, WHITE, "01", 28)
        await self.card(s, 171.7, 47, 151.6, 112, "Для поставщика данных", "Вознаграждение за использование его информации в коммерческих смарт-контрактах.", WHITE, INK, INK, "02", 28)

        # 9 — scenarios
        s = await self.standard_slide("Потенциальные сценарии применения ПКСК")
        scenarios = [
            ("Безопасные сделки", "Контроль оплаты и расходования средств", PURPLE),
            ("Автоматические платежи", "Регулярные услуги и накопления", TEAL),
            ("Целевое использование", "Параметры расходования средств", ORANGE),
            ("Казначейские операции", "Бюджеты и закупки организаций", BLUE),
            ("Страховые выплаты", "Выплата при наступлении события", PURPLE),
            ("Благотворительность", "Распределение средств и отчётность", TEAL),
        ]
        for i, (title, body, accent) in enumerate(scenarios):
            col, row = i % 3, i // 3
            x, y = 15.3 + col * 104.55, 39 + row * 67
            await self.shape(s, "rounded_rectangle", x, y, 99, 59, WHITE, LINE, 0.5)
            await self.shape(s, "oval", x + 7, y + 7, 10, 10, accent, accent)
            await self.text(s, f"{i+1:02d}", x + 7, y + 7, 10, 10, 10, "JetBrains Mono", WHITE, True, "center", "middle")
            await self.text(s, title, x + 22, y + 6, 69, 15, 17, "Actay Wide Bd", INK, True)
            await self.text(s, body, x + 8, y + 27, 83, 23, 12, "Inter", INK)

        # 10 — timeline
        s = await self.standard_slide("Дальнейшие шаги", MUTED)
        await self.shape(s, "rectangle", 25, 102.4, 288, 1.2, LINE, LINE)
        milestones = [
            ("18.06.2026", "Концепция опубликована", 38, 65, PURPLE),
            ("до 30.09.2026", "Обратная связь участников рынка", 115, 112, TEAL),
            ("до 31.03.2027", "НИР по вариантам создания и применения ПКСК", 192, 59, ORANGE),
            ("TBD", "Решение о реализации с учётом технической модели, монетизации и проверки", 269, 112, BLUE),
        ]
        for date, body, x, y, accent in milestones:
            await self.shape(s, "oval", x - 4, 99, 8, 8, accent, accent)
            await self.text(s, date, x - 28, y, 56, 9, 14, "JetBrains Mono", accent, True, "center")
            await self.text(s, body, x - 31, y + 12, 62, 30, 12, "Inter", INK, False, "center")

        # 11 — discussion questions
        s = await self.standard_slide("Вопросы для обсуждения")
        questions = [
            "Согласны ли вы с предложенной архитектурой и распределением ролей?",
            "Какие дополнительные функции нужны для масштабирования ПКСК?",
            "Какие внешние источники данных необходимо предусмотреть?",
            "Какие модели монетизации нужны разработчикам и поставщикам данных?",
            "Какие новые сценарии применения ПКСК вы предлагаете?",
        ]
        for i, question in enumerate(questions):
            y = 37 + i * 27
            await self.shape(s, "rounded_rectangle", 15.3, y, 308.1, 22, MUTED if i % 2 == 0 else WHITE, MUTED if i % 2 == 0 else LINE, 0.5)
            await self.shape(s, "oval", 21, y + 5, 12, 12, PURPLE if i == 0 else PERIWINKLE, PURPLE if i == 0 else PERIWINKLE)
            await self.text(s, f"{i+1:02d}", 21, y + 5, 12, 12, 10, "JetBrains Mono", WHITE, True, "center", "middle")
            await self.text(s, question, 41, y + 4, 272, 14, 15, "Inter", INK, i == 0, "left", "middle")

        # 12 — appendix divider
        response = await self.call("add_slide", {"layout_index": 0, "presentation_id": self.presentation_id})
        s = int(response["slide_index"])
        await self.shape(s, "rectangle", 0, 0, 338.67, 190.5, TEAL, TEAL)
        await self.text(s, "04", 13, 18, 90, 57, 145, "Actay Wide Bd", SOFT, True)
        await self.text(s, "ПРИЛОЖЕНИЯ", 15, 80, 242, 31, 40, "Actay Wide Bd", WHITE, True)

        # 13 — operator conclusion
        s = await self.standard_slide("Оператор платформы коммерческих смарт-контрактов", MUTED)
        await self.card(s, 15.3, 39, 308.1, 42, "Вывод", "На первом этапе роль оператора ПКСК целесообразно выполнять Банку России.", PURPLE, WHITE, WHITE, None, 24)
        await self.card(s, 15.3, 87, 151.5, 72, "Равный доступ", "ПКСК — компонент инфраструктуры ПлЦР. Доступ предоставляется всем участникам на равных условиях; сервисы последней мили создают участники рынка.", WHITE, INK, INK, "02", 18)
        await self.card(s, 172, 87, 151.4, 72, "В дальнейшем", "Могут быть рассмотрены другие модели развития, включая передачу инфраструктуры участникам рынка.", WHITE, INK, INK, "03", 18)

        # 14 — benefits/risks/mitigations
        s = await self.standard_slide("Преимущества и риски, связанные с созданием ПКСК", MUTED)
        await self.card(s, 15.3, 39, 94, 130, "Преимущества", "• повышение конкуренции\n• развитие инновационных сервисов\n• привлечение пользователей\n• коммерциализация смарт-контрактов", WHITE, INK, INK, "01", 20)
        await self.card(s, 122.3, 39, 94, 130, "Риски", "• нагрузка на инфраструктуру\n• уязвимости смарт-контрактов\n• ошибки кода и внешних данных\n• взлом смарт-контракта", INK, WHITE, WHITE, "02", 20)
        await self.card(s, 229.3, 39, 94, 130, "Меры", "• регламентные ограничения\n• безопасная разработка\n• проверка кода и диверсификация данных\n• строгий контроль доступа", ORANGE, WHITE, WHITE, "03", 20)

        await self.call(
            "set_core_properties",
            {
                "title": "Концепция платформы коммерческих смарт-контрактов",
                "subject": "ПКСК для АСРОС в шаблоне Платёжный ландшафт",
                "author": "Банк России",
                "presentation_id": self.presentation_id,
            },
        )
        await self.call("save_presentation", {"file_path": str(OUTPUT), "presentation_id": self.presentation_id})
        LOG.write_text(json.dumps(self.log, ensure_ascii=False, indent=2), encoding="utf-8")


async def async_main() -> None:
    prepare_base()
    executable = os.environ["PPT_MCP_EXE"]
    params = StdioServerParameters(command=executable, args=[])
    async with stdio_client(params) as (read_stream, write_stream):
        async with ClientSession(read_stream, write_stream) as session:
            await session.initialize()
            await Builder(session).build()


if __name__ == "__main__":
    asyncio.run(async_main())
