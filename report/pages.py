"""Presentation pages. All figures and native charts link to the input sheets."""
from datetime import datetime

from .formulas import divide, link, ref, total


COLORS = {
    "teal": "00627A", "green": "77B900", "total": "B7DDE8",
    "refund": "92C43D", "unreachable": "D9A72C", "false_positive": "006633",
    "pending": "A6A6A6", "authority_refund": "6CAED6", "other": "B4A7D6",
    "eff_amount": "005B63", "eff_count": "7E245A",
}
LABELS = {"refund": "With client refund", "unreachable": "Customer not reachable",
          "false_positive": "False positive balance", "pending": "To be processed",
          "authority_refund": "Public authority refund", "other": "Other processing"}


def change(now, prior):
    return f'IF(OR(COUNT({now},{prior})<>2,{prior}=0),"",{now}/{prior}-1)'


def money(value, currency, per_contract=False):
    """Rounded captions only; exact values remain in the tables."""
    if per_contract:
        rounded = f'TEXT(ROUND({value},-1),"#,##0")'
    else:
        rounded = (f'IF(ABS({value})>=1000000,TEXT({value}/1000000,"0.0")&"m",'
                   f'IF(ABS({value})>=1000,TEXT({value}/1000,"0")&"k",TEXT({value},"#,##0")))')
    return f'{rounded}&" {currency}"'


class Pages:
    def __init__(self, ctx):
        self.c = ctx
        self.book = ctx.book
        self.sheets = ctx.sheets
        self.helper_row = 0
        base = {"font_name": "Arial", "font_size": 10, "valign": "vcenter"}
        border = {"border": 1, "border_color": "8B969B"}
        self.f = {}
        for name, props in {
            "body": border,
            "label": {**border, "text_wrap": True},
            "num": {**border, "num_format": "#,##0;(#,##0);0", "align": "right"},
            "pct": {**border, "num_format": "0.0%", "align": "right"},
            "total": {**border, "bg_color": COLORS["total"], "bold": True, "num_format": "#,##0;(#,##0);0", "align": "right"},
            "totalpct": {**border, "bg_color": COLORS["total"], "bold": True, "num_format": "0.0%", "align": "right"},
            "header": {**border, "bg_color": "EAF3F4", "bold": True, "text_wrap": True, "align": "center"},
            "country_title": {"font_size": 24, "font_color": "FFFFFF", "bg_color": COLORS["teal"]},
            "global_title": {"font_size": 23, "font_color": "173331", "bg_color": COLORS["green"]},
            "note": {"font_size": 9, "font_color": "526269", "text_wrap": True},
            "insight": {"font_size": 12, "text_wrap": True, "valign": "top", "font_color": "263A42"},
            "footer": {"font_size": 8, "font_color": "526269"},
            "helper": {"num_format": "#,##0.00"},
        }.items():
            self.f[name] = self.book.add_format({**base, **props})

    def cell(self, sheet, row, first, last, text="", style="body", expression=None, rows=1):
        sh = self.sheets[sheet]
        if first != last or rows != 1:
            sh.merge_range(row, first, row + rows - 1, last, "", self.f[style])
        if expression is not None:
            sh.write_formula(row, first, "=" + expression.lstrip("="), self.f[style], "")
        else:
            sh.write(row, first, text, self.f[style])

    def page(self, sheet, title, country=False, offset=0, height=44):
        sh = self.sheets[sheet]
        sh.hide_gridlines(2)
        sh.set_zoom(75)
        sh.set_column(0, 31, 5.1)
        sh.set_column(0, 0, 2.6)
        sh.set_landscape()
        sh.set_paper(9)
        sh.fit_to_pages(1, 1 if sheet != "Global" else 2)
        sh.set_margins(.2, .2, .25, .25)
        sh.print_area(0, 0, offset + height - 1, 31)
        for row in range(offset, offset + height):
            sh.set_row(row, 18)
        color = COLORS["teal" if country else "green"]
        rail = self.book.add_format({"bg_color": color})
        for row in range(offset, offset + height):
            sh.write_blank(row, 0, None, rail)
        self.cell(sheet, offset + 1, 1, 15 if country else 31, title,
                  "country_title" if country else "global_title", rows=3)
        self.cell(sheet, offset + height - 1, 1, 31,
                  f"Positive Balance   |   {self.c.period}   |   {self.c.end:%d/%m/%Y}", "footer")

    def block(self, title, headers, rows):
        sh = self.sheets["GraphData"]
        r = self.helper_row
        sh.write(r, 0, title)
        sh.write_row(r + 1, 0, headers)
        first = r + 2
        for i, row in enumerate(rows):
            for j, value in enumerate(row):
                if j == 0:
                    sh.write(first + i, j, value)
                else:
                    sh.write_formula(first + i, j, "=" + value, self.f["helper"], "")
        self.helper_row = first + len(rows) + 3
        return {"first": first, "last": first + len(rows) - 1, "rows": rows}

    @staticmethod
    def series(block, column):
        return ["GraphData", block["first"], column, block["last"], column]

    @staticmethod
    def href(block, row, column):
        return ref("GraphData", block["first"] + row, column)

    def chart_style(self, chart, title, width=600, height=280, percent=False):
        chart.set_title({"name": title, "name_font": {"name": "Arial", "size": 12, "bold": False}})
        chart.set_size({"width": width, "height": height})
        chart.set_chartarea({"border": {"color": "D6DEDF"}, "fill": {"color": "FFFFFF"}})
        chart.set_plotarea({"border": {"none": True}, "fill": {"color": "FFFFFF"}})
        chart.set_x_axis({"num_font": {"name": "Arial", "size": 8}, "line": {"color": "BEC9CD"}})
        axis = {"min": 0, "num_format": "0%" if percent else "#,##0", "num_font": {"size": 8},
                "line": {"none": True}, "major_gridlines": {"visible": True, "line": {"color": "E2E7E9"}}}
        if percent:
            axis.update(max=1, major_unit=.2)
        chart.set_y_axis(axis)
        chart.set_legend({"position": "bottom", "font": {"name": "Arial", "size": 8}})
        chart.show_blanks_as("gap")
        chart.show_hidden_data()

    def grouped(self, countries):
        result = []
        ids = {c["id"] for c in countries}
        for c in countries:
            if c["id"] == "AT" and "DE" in ids:
                continue
            if c["id"] == "DE" and "AT" in ids:
                result.append(("Germany + Austria", ["DE", "AT"]))
            else:
                result.append((c["name"], [c["id"]]))
        return result

    def stock_matrix(self, countries, title):
        rows = []
        for name, members in self.grouped(countries):
            prev = total([self.c.stock[self.c.previous, x, "TOTAL"]["total_eur"] for x in members])
            now = total([self.c.stock[self.c.period, x, "TOTAL"]["total_eur"] for x in members])
            vals = [name, prev, now, change(now, prev)]
            for kind in ("total_eur", "pending_eur"):
                vals += [total([self.c.stock[self.c.period, x, v][kind] for x in members]) for v in self.c.vintages]
            rows.append(vals)
        return self.block(title, ["Country", "Prior", "Current", "Change"] +
                          [kind + " " + v for kind in ("Total", "Pending") for v in self.c.vintages], rows)

    def vintage_chart(self, block, first, title, maximum):
        chart = self.book.add_chart({"type": "column", "subtype": "stacked"})
        for i, (label, color) in enumerate(zip(self.c.vintages, ["0095B6", "D9A72C", "77B900"])):
            chart.add_series({"name": label, "categories": self.series(block, 0), "values": self.series(block, first + i),
                              "fill": {"color": color}, "border": {"none": True}, "gap": 85})
        scale = self.book.add_chart({"type": "line"})
        scale.add_series({"name": "Common scale", "categories": self.series(block, 0), "values": maximum,
                          "line": {"none": True}, "marker": {"type": "none"}})
        chart.combine(scale)
        self.chart_style(chart, title, 600, 265)
        chart.set_legend({"position": "bottom", "font": {"size": 8}, "delete_series": [3]})
        return chart

    def stock_page(self, sheet, title, countries, comment_key, noncore=False):
        self.page(sheet, title + ": Stock analysis")
        self.cell(sheet, 4, 1, 31, f"EUR amounts. Both {self.c.previous} and {self.c.period} use {self.c.period} closing exchange rates.", "note", rows=2)
        block = self.stock_matrix(countries, sheet + " stock")
        spans = [(1, 6), (7, 9), (10, 12), (13, 15)]
        for (a, b), label in zip(spans, ["Countries", self.c.previous, self.c.period, "Evolution\ncurrent / prior"]):
            self.cell(sheet, 7, a, b, label, "header", rows=3)
        for i, (name, _) in enumerate(self.grouped(countries)):
            for j, (a, b) in enumerate(spans):
                self.cell(sheet, 10 + i, a, b, name if j == 0 else "", "body" if j == 0 else "pct" if j == 3 else "num",
                          None if j == 0 else link(self.href(block, i, j)))
        end = 10 + len(block["rows"])
        self.cell(sheet, end, 1, 6, "TOTAL", "total")
        totals = [total([self.href(block, i, j) for i in range(len(block["rows"]))]) for j in (1, 2)]
        self.cell(sheet, end, 7, 9, style="total", expression=totals[0])
        self.cell(sheet, end, 10, 12, style="total", expression=totals[1])
        self.cell(sheet, end, 13, 15, style="totalpct", expression=change(totals[1], totals[0]))
        note = "Total stock = balances to process + processed balances still held. CST accounts are separate."
        self.cell(sheet, max(end + 2, 25), 1, 15, note, "note", rows=3)
        self.cell(sheet, max(end + 5, 29), 1, 15, style="insight", expression=self.c.comments[comment_key], rows=8)
        if noncore:
            self.noncore_tables(sheet, countries, block)
        else:
            # Both charts include the same invisible primary-axis series. This
            # makes their automatic monetary scales follow the same maximum.
            stacks = self.block(sheet + " plotted stack totals", ["Country", "Total", "Pending"],
                                [[r[0]] + [total([self.href(block, i, j) for j in range(start, start + 3)])
                                           for start in (4, 7)] for i, r in enumerate(block["rows"])])
            sums = [self.href(stacks, i, j) for i in range(len(stacks["rows"])) for j in (1, 2)]
            joined = ",".join(sums)
            maximum = f'IF(COUNT({joined})=0,"",MAX({joined}))'
            scale = self.block(sheet + " common axis", ["Country", "Maximum"], [[r[0], maximum] for r in block["rows"]])
            for row, first, text in [(7, 4, "Total stock"), (23, 7, "Stock to be processed")]:
                chart = self.vintage_chart(block, first, f"{text} in EUR: {self.c.period}", self.series(scale, 1))
                self.sheets[sheet].insert_chart(row, 17, chart)

    def noncore_tables(self, sheet, countries, block):
        spans = [(17, 21), (22, 24), (25, 26), (27, 28), (29, 31)]
        for (a, b), label in zip(spans, ["Stock in EUR", "Total"] + self.c.vintages):
            self.cell(sheet, 7, a, b, label, "header", rows=3)
        for i, c in enumerate(countries):
            for j, (a, b) in enumerate(spans):
                col = 2 if j == 1 else j + 2
                self.cell(sheet, 10 + i, a, b, c["name"] if j == 0 else "", "body" if j == 0 else "num",
                          None if j == 0 else link(self.href(block, i, col)))
        row = 10 + len(countries)
        self.cell(sheet, row, 17, 21, "TOTAL NON CORE", "total")
        for j, (a, b) in enumerate(spans[1:], 1):
            col = 2 if j == 1 else j + 2
            self.cell(sheet, row, a, b, style="total", expression=total([self.href(block, i, col) for i in range(len(countries))]))
        self.cell(sheet, 20, 17, 31, "Waiting accounts for Nordics (CST)", "header", rows=2)
        spans = [(17, 21), (22, 25), (26, 29), (30, 31)]
        for (a, b), label in zip(spans, ["Country", self.c.previous + " EUR", self.c.period + " EUR", "Change"]):
            self.cell(sheet, 22, a, b, label, "header", rows=3)
        for i, c in enumerate(x for x in countries if x.get("cst")):
            prior, now = self.c.cst[self.c.previous, c["id"]], self.c.cst[self.c.period, c["id"]]
            self.cell(sheet, 25 + i, 17, 21, c["name"])
            for (a, b), expression, style in [(spans[1], prior, "num"), (spans[2], now, "num"), (spans[3], change(now, prior), "pct")]:
                self.cell(sheet, 25 + i, a, b, style=style, expression=link(expression))
        self.cell(sheet, 30, 17, 31, "CST balances are entered separately and excluded from positive-balance stock totals.", "note", rows=5)

    def group_efficiency(self, members, period, count=False):
        if len(members)==1:
            return self.c.metrics[period,members[0]]['eff_count' if count else 'eff_amount']
        field, base = ("processed_count", "count") if count else ("processed_eur", "amount_eur")
        numerator = total([self.c.flow[period, x][0][field] for x in members])
        denominator = total([self.c.flow[period, x][0][base] for x in members])
        return divide(numerator, denominator)

    def flow_page(self, sheet, title, countries, comment_key, offset=0):
        groups = self.grouped([c for c in countries if c["flow"]])
        height = max(44, len(groups) * 2 + 27)
        self.page(sheet, title + ": Monthly inflow and treatment efficiency", offset=offset, height=height)
        self.cell(sheet, offset + 4, 1, 31,
                  "EUR amounts. Average = six monthly incoming amounts / 6. Efficiency uses the oldest monthly cohort (M-5) in each quarter. Brazil and Romania are outside cohort efficiency.", "note", rows=2)
        months = self.c.months(self.c.period)
        rows = [[month.strftime("%b-%y")] + [total([self.c.flow[self.c.period, x][i]["amount_eur"] for x in ids]) for _, ids in groups]
                for i, month in enumerate(months)]
        monthly = self.block(sheet + " monthly flow", ["Month"] + [g[0] for g in groups], rows)
        chart = self.book.add_chart({"type": "column", "subtype": "stacked"})
        palette = ["00627A", "B75132", "4AA3B2", "7E245A", "549742", "D9A72C", "344D67", "CD5858", "6787A0", "809C4B", "B4A7D6"]
        for i, (name, _) in enumerate(groups, 1):
            chart.add_series({"name": name, "categories": self.series(monthly, 0), "values": self.series(monthly, i),
                              "fill": {"color": palette[(i - 1) % len(palette)]}, "border": {"none": True}})
        self.chart_style(chart, "Monthly flow in EUR", 520, 275)
        self.sheets[sheet].insert_chart(offset + 7, 1, chart)
        effrows = [[name, self.group_efficiency(ids, self.c.previous, True), self.group_efficiency(ids, self.c.period, True),
                    self.group_efficiency(ids, self.c.previous), self.group_efficiency(ids, self.c.period)] for name, ids in groups]
        eff = self.block(sheet + " efficiency", ["Country", "Previous number", "Current number", "Previous amount", "Current amount"], effrows)
        bars, lines = self.book.add_chart({"type": "column"}), self.book.add_chart({"type": "line"})
        for col, period, color in [(1, self.c.previous, "C5E3E6"), (2, self.c.period, "0095B6")]:
            bars.add_series({"name": "Number " + period, "categories": self.series(eff, 0), "values": self.series(eff, col),
                             "fill": {"color": color}, "border": {"none": True}})
        for col, period, dash in [(3, self.c.previous, "dash"), (4, self.c.period, "solid")]:
            lines.add_series({"name": "Amount " + period, "categories": self.series(eff, 0), "values": self.series(eff, col),
                              "line": {"color": "C04040", "width": 2, "dash_type": dash}, "marker": {"type": "none"}})
        bars.combine(lines)
        self.chart_style(bars, "Efficiency after 6 months (M-5 cohort)", 520, 275, True)
        self.sheets[sheet].insert_chart(offset + 23, 1, bars)
        spans = [(14, 18), (19, 20), (21, 22), (23, 24), (25, 26), (27, 28), (29, 30), (31, 31)]
        self.sheets[sheet].set_column(31, 31, 10.6)
        for (a, b), label in zip(spans, ["Monthly flow in EUR", "Monthly average"] + [m.strftime("%b-%y") for m in months]):
            self.cell(sheet, offset + 7, a, b, label, "header", rows=3)
        for i, (name, ids) in enumerate(groups):
            row = offset + 11 + i
            self.cell(sheet, row, 14, 18, name)
            self.cell(sheet, row, 19, 20, style="num", expression=total([self.c.metrics[self.c.period, x]["avg_eur"] for x in ids]))
            for j, (a, b) in enumerate(spans[2:]):
                self.cell(sheet, row, a, b, style="num", expression=link(self.href(monthly, j, i + 1)))
        self.cell(sheet, offset + 10, 14, 18, "TOTAL", "total")
        for a, b in spans[1:]:
            values = [ref(sheet, offset + 11 + i, a) for i in range(len(groups))]
            self.cell(sheet, offset + 10, a, b, style="total", expression=total(values))
        row = max(offset + 22, offset + 13 + len(groups))
        self.cell(sheet, row, 14, 18, "Country", "header", rows=3)
        self.cell(sheet, row, 19, 24, "Efficiency in amount", "header")
        self.cell(sheet, row, 25, 31, "Efficiency in number", "header")
        sections = [(19, 21, self.c.previous, 3), (22, 24, self.c.period, 4), (25, 27, self.c.previous, 1), (28, 31, self.c.period, 2)]
        for a, b, label, _ in sections:
            self.cell(sheet, row + 1, a, b, label, "header", rows=2)
        for i, (name, _) in enumerate(groups):
            self.cell(sheet, row + 3 + i, 14, 18, name)
            for a, b, _, col in sections:
                self.cell(sheet, row + 3 + i, a, b, style="pct", expression=link(self.href(eff, i, col)))
        self.cell(sheet, row + 4 + len(groups), 14, 31, style="insight", expression=self.c.comments[comment_key], rows=3)

    def distribution(self, sheet, country, kind, start, left=17, right=31):
        rows = self.c.distributions[country["id"], kind]
        sums = self.c.dist_total[country["id"], kind]
        # Same five numerical/text columns as the supplied slide tables.
        spans = [(20, 22), (23, 24), (25, 27), (28, 29), (30, 31)]
        self.cell(sheet, start, left, 19, "By step of amount" if kind == "bands" else "By date of positive balance", "header", rows=len(rows))
        for i, item in enumerate(rows):
            self.cell(sheet, start + i, 20, 22, item["label"], "label")
            expressions = [item["count"], item["amount"], divide(item["count"], sums["count"]), divide(item["amount"], sums["amount"])]
            for (a, b), expression, style in zip(spans[1:], expressions, ["num", "num", "pct", "pct"]):
                self.cell(sheet, start + i, a, b, style=style, expression=link(expression))
        end = start + len(rows)
        self.cell(sheet, end, left, 22, "Total:", "total")
        for (a, b), expression, style in zip(spans[1:], [sums["count"], sums["amount"], divide(sums["count"], sums["count"]), divide(sums["amount"], sums["amount"])], ["total", "total", "totalpct", "totalpct"]):
            self.cell(sheet, end, a, b, style=style, expression=link(expression))
        return end + 2

    def country_chart(self, country, sheet):
        eid = country["id"]
        fields = ["refund", "false_positive", "pending", "unreachable", "authority_refund", "other"]
        rows = [[m["month"].strftime("%b-%y")] + [m[k] for k in fields] + [m["eff_amount"], m["eff_count"]]
                for m in self.c.flow[self.c.period, eid]]
        block = self.block(eid + " monthly chart", ["Month"] + [LABELS[k] for k in fields] + ["Efficiency amount", "Efficiency number"], rows)
        bars, lines = self.book.add_chart({"type": "column", "subtype": "stacked"}), self.book.add_chart({"type": "line"})
        for i, k in enumerate(fields, 1):
            bars.add_series({"name": LABELS[k], "categories": self.series(block, 0), "values": self.series(block, i),
                             "fill": {"color": COLORS[k]}, "border": {"none": True}, "gap": 70})
        for i, k, label, position in [(7, "eff_amount", "Efficiency in amount", "above"), (8, "eff_count", "Efficiency in number", "below")]:
            lines.add_series({"name": label, "categories": self.series(block, 0), "values": self.series(block, i), "y2_axis": True,
                              "line": {"color": COLORS[k], "width": 2.25}, "marker": {"type": "none"},
                              "data_labels": {"value": True, "position": position, "num_format": "0%", "font": {"size": 8, "color": COLORS[k]}}})
        bars.combine(lines)
        self.chart_style(bars, f"{country['name']}: Monthly inflow in {country['currency']} and efficiency", 640, 360)
        bars.set_plotarea({"layout": {"x": .11, "y": .18, "width": .79, "height": .58}, "border": {"none": True}})
        lines.set_y2_axis({"min": 0, "max": 1, "major_unit": .2, "num_format": "0%", "num_font": {"size": 8}, "major_gridlines": {"visible": False}, "line": {"none": True}})
        self.sheets[sheet].insert_chart(6, 1, bars)
        self.cell(sheet, 26, 1, 15, "Efficiency scale: 0–100%. Review Checks before using the charts.", "note", rows=2)

    def brazil_chart(self, country, sheet):
        rows = [[m["month"].strftime("%b-%y"), m["in"], m["out"]] for m in self.c.movements[self.c.period, "BR"]]
        block = self.block("Brazil calendar movements", ["Month", "IN", "OUT"], rows)
        bars = self.book.add_chart({"type": "column"})
        for i, name, color in [(1, "IN", "D66B28"), (2, "OUT", "77B900")]:
            bars.add_series({"name": name, "categories": self.series(block, 0), "values": self.series(block, i),
                             "fill": {"color": color}, "border": {"none": True}})
        self.chart_style(bars, "Brazil: Monthly IN and OUT in " + country["currency"], 640, 360)
        self.sheets[sheet].insert_chart(6, 1, bars)
        self.cell(sheet, 26, 1, 15, "Calendar receipts and outflows. These are not cohort treatment-efficiency measures.", "note", rows=2)

    def country_page(self, country):
        eid, currency = country["id"], country["currency"]
        sheet = f"{eid} {country['name']}"
        show_bands = bool(country["bands"]) and eid not in ("UK", "ZA", "BR")
        table_rows = len(self.c.distributions[eid, "vintages"]) + 2
        if show_bands:
            table_rows += len(self.c.distributions[eid, "bands"]) + 2
        notes = max(29, 7 + table_rows + 2)
        self.page(sheet, country["name"] + (" in " + currency if currency != "EUR" else ""), True, height=notes + 13)
        self.cell(sheet, 4, 1, 15, f"Reporting at {self.c.end:%d %B %Y}. Amounts in {currency}.", "note", rows=2)
        if country["flow"]:
            self.country_chart(country, sheet)
        elif eid == "BR":
            self.brazil_chart(country, sheet)
        else:
            self.cell(sheet, 8, 1, 15, "Stock reporting", "header", rows=2)
            self.cell(sheet, 12, 1, 15, country["name"] + " is reported on a stock-only basis. Enter a confirmed zero as 0; leave unavailable figures blank.", "note", rows=5)
        self.cell(sheet, 1, 17, 22, "STOCK OF POSITIVE BALANCES\nKPI_3", "header", rows=4)
        self.cell(sheet, 1, 23, 31, self.c.end.strftime("%d/%m/%Y"), "header")
        for a, b, label in [(23, 24, "Number of\ncontracts"), (25, 27, "Total amount\n" + currency), (28, 29, "% in\nnumber"), (30, 31, "% in\namount")]:
            self.cell(sheet, 2, a, b, label, "header", rows=3)
        row = 6
        if show_bands:
            row = self.distribution(sheet, country, "bands", row)
        row = self.distribution(sheet, country, "vintages", row)
        if eid in ("UK", "ZA"):
            self.cell(sheet, row, 17, 31, f"Local-currency amount bands are shown on UK ZA Amount bands. Thresholds and amounts are in {currency}.", "note", rows=2)
        elif show_bands and country["band_currency"] != currency:
            self.cell(sheet, row, 17, 31, f"Band thresholds: {country['band_currency']}. Reported amounts: {currency}.", "note", rows=2)
        metrics = self.c.metrics[self.c.period, eid]
        caption_row = notes
        if country["flow"] or eid == "BR":
            avg = metrics["avg_local"]
            expression = f'IF(ISNUMBER({avg}),"Average monthly new flow: "&{money(avg, currency)}&".","")'
            if country["flow"]:
                bal = metrics["avg_contract"]
                expression = f'IF(COUNT({avg},{bal})=2,"Average monthly new flow: "&{money(avg, currency)}&". Average balance per contract: "&{money(bal, currency, True)}&".","")'
            self.cell(sheet, caption_row, 1, 31, style="insight", expression=expression, rows=2)
            caption_row += 2
        if country["flow"]:
            a, n = metrics["eff_amount"], metrics["eff_count"]
            self.cell(sheet, caption_row, 1, 31, style="insight",
                      expression=f'IF(COUNT({a},{n})=2,"Oldest cohort (M-5): "&TEXT({a},"0%")&" treated in amount and "&TEXT({n},"0%")&" in number.","")', rows=2)
            caption_row += 2
        current = self.c.stock[self.c.period, eid, "TOTAL"]["total"]
        prior = self.c.stock[self.c.previous, eid, "TOTAL"]["total"]
        self.cell(sheet, caption_row, 1, 31, style="insight",
                  expression=f'IF(ISNUMBER({current}),"Total stock: "&{money(current, currency)}&".","")', rows=2)
        delta = change(current, prior)
        self.cell(sheet, caption_row + 2, 1, 31, style="insight",
                  expression=f'IF(ISNUMBER({delta}),"Change versus {self.c.previous}: "&TEXT({delta},"0%")&".","")', rows=2)
        self.cell(sheet, caption_row + 4, 1, 31, style="insight", expression=self.c.comments[eid], rows=3)

    def local_bands(self):
        sheet = "UK ZA Amount bands"
        self.page(sheet, "UK and South Africa: Local-currency amount bands")
        self.cell(sheet, 4, 1, 31, "Enter counts and local amounts classified against the stated local-currency thresholds. Do not relabel or convert already aggregated EUR bands.", "note", rows=2)
        for offset, eid in [(7, "UK"), (23, "ZA")]:
            country = next(c for c in self.c.countries if c["id"] == eid)
            self.cell(sheet, offset, 1, 31, f"{country['name']} in {country['currency']}", "header", rows=2)
            spans = [(1, 10), (11, 15), (16, 21), (22, 26), (27, 31)]
            for (a, b), label in zip(spans, ["Amount band (" + country["band_currency"] + ")", "Contracts", "Amount " + country["currency"], "% in number", "% in amount"]):
                self.cell(sheet, offset + 2, a, b, label, "header", rows=2)
            totals = self.c.dist_total[eid, "bands"]
            rows = self.c.distributions[eid, "bands"]
            for i, item in enumerate(rows + [{"label": "Total", **totals}]):
                is_total = i == len(rows)
                self.cell(sheet, offset + 4 + i, 1, 10, item["label"], "total" if is_total else "body")
                expressions = [item["count"], item["amount"], divide(item["count"], totals["count"]), divide(item["amount"], totals["amount"])]
                for j, ((a, b), expression) in enumerate(zip(spans[1:], expressions)):
                    self.cell(sheet, offset + 4 + i, a, b, style=("totalpct" if is_total else "pct") if j >= 2 else ("total" if is_total else "num"), expression=link(expression))

    def build(self):
        core = [c for c in self.c.countries if c["group"] == "core"]
        noncore = [c for c in self.c.countries if c["group"] == "noncore"]
        self.stock_page("Global", "All countries", self.c.countries, "GLOBAL")
        self.flow_page("Global", "All countries", self.c.countries, "GLOBAL", 45)
        self.sheets["Global"].set_h_pagebreaks([45])
        self.stock_page("CORE Stock", "CORE countries", core, "CORE")
        self.flow_page("CORE Flows", "CORE countries", core, "CORE")
        self.stock_page("NON CORE Stock", "NON CORE countries", noncore, "NONCORE", True)
        for country in self.c.countries:
            self.country_page(country)
        self.local_bands()
        self.sheets["GraphData"].hide()
        self.sheets["Global"].activate()


def build_pages(ctx):
    Pages(ctx).build()
