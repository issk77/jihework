"""受限的指标定义。字段来自工作台的固定表结构，配置不接受 SQL 或表达式。"""

ROLES = {"orders": "03", "items": "04", "sessions": "06"}
KEYS = {"orders": ("order_id", "user_id"), "items": ("order_id", "product_id"), "sessions": ("session_id",)}


def parts(calc):
    if calc.get("type") == "ratio":
        return (calc.get("numerator"), calc.get("denominator"))
    return (calc,)


def validate(calc, grain, sources):
    """Return the required columns and editable rules for this calculation."""
    if not isinstance(calc, dict) or calc.get("type") not in ("sum", "distinct", "ratio"):
        raise ValueError("指标类型只允许求和、去重计数或比率。")
    source = calc.get("source")
    if not isinstance(source, str) or source not in ROLES:
        raise ValueError("指标来源请选择订单、明细或会话。")
    if grain not in ("月份", "品类") or (grain == "品类" and source != "items"):
        raise ValueError("按品类分组须使用订单明细。")
    scope = calc.get("filter")
    if scope not in ("all", "states", "numerator") or (scope == "numerator" and calc["type"] != "ratio"):
        raise ValueError("状态过滤请选择全部、筛选全组或只筛选分子。")
    if source == "sessions" and scope == "states":
        raise ValueError("会话仅支持全部会话或按成功标记筛选分子。")
    role = ROLES[source]
    base = {"type", "source", "filter"}
    if "dedup_scope" in calc:
        valid = (calc["dedup_scope"] == "eligible" and source == "orders" and scope == "states"
                 and calc["type"] == "ratio" and calc.get("denominator") == {"type": "distinct", "key": "order_id"}
                 and calc.get("numerator") in ({"type": "sum", "field": "商品金额", "adjust": True},
                                                {"type": "distinct", "key": "order_id", "event": "positive_refund_month_end"}))
        if not valid:
            raise ValueError("筛选后去重仅支持调整成交金额或月末正额退款订单数除以有效订单数。")
        base.add("dedup_scope")
    required = {"06": ["session_id", "会话时间"]} if source == "sessions" else {"03": ["order_id"]}
    rules = [] if source == "sessions" else ["time_field"]
    if source == "items":
        required["04"] = ["order_id"]
    if scope != "all":
        if source == "sessions":
            required["06"].append("会话结果")
        else:
            required["03"].append("订单状态")
            rules.append("states")
    rules.append("deduplicate")
    if source == "sessions" and scope == "numerator":
        rules.extend(["success", "all_sessions"])
    if calc["type"] == "ratio" and calc.keys() - base - {"numerator", "denominator"}:
        raise ValueError("比率定义包含未知字段，禁止 SQL 和公式。")
    for part in parts(calc):
        if not isinstance(part, dict) or part.get("type") not in ("sum", "distinct"):
            raise ValueError("分子和分母须分别定义为求和或去重计数。")
        allowed = base.copy() if part is calc else {"type"}
        if part["type"] == "sum":
            field = part.get("field")
            allowed.update(("field", "adjust"))
            if not isinstance(field, str) or field not in sources[role]["columns"]:
                raise ValueError(f"{source} 不存在取数字段「{field}」。")
            if sources[role]["columns"][field] not in ("INTEGER", "REAL") or not field.isidentifier():
                raise ValueError(f"求和字段「{field}」必须是数值列。")
            if type(part.get("adjust", False)) is not bool or (part.get("adjust") and field != "商品金额"):
                raise ValueError("优惠、运费和退款调整仅适用于商品金额。")
            if part.get("adjust"):
                rules.extend(["deduct_discount", "include_shipping", "refund_cutoff"])
        else:
            field = part.get("key")
            allowed.add("key")
            if part is calc.get("numerator") and calc.get("dedup_scope") == "eligible":
                allowed.add("event")
                required["05"] = ["order_id", "退款时间", "退款金额"]
            if field not in KEYS[source]:
                raise ValueError(f"{source} 不存在可用的去重键「{field}」，可选 {'、'.join(KEYS[source])}。")
        if part.keys() - allowed:
            raise ValueError("定义包含未知或与类型不匹配的字段，禁止 SQL 和公式。")
        if field not in required[role]:
            required[role].append(field)
    if grain == "品类":
        rules.append("category_source")
    return required, list(dict.fromkeys(rules))


def thresholds(tolerance, materiality):
    if (not isinstance(tolerance, dict) or tolerance.keys() != {"absolute", "relative"}
            or any(type(x) not in (int, float) or not 0 <= x < float("inf")
                   for x in (*tolerance.values(), materiality))):
        raise ValueError("绝对容差、相对容差和重要性必须是有限非负数。")


def check_ratio(calc, values):
    if calc["type"] == "ratio":
        if not values:
            raise ValueError("没有符合口径的分组，无法验证比率分母，请核对期间与状态。")
        invalid = [k for k, v in values.items() if v is None]
        if invalid:
            raise ValueError("比率分母为零或为空，请核对分组 " + "、".join(invalid[:10]) + "。")


def eligible_orders(calc, rule, dates, states, projection):
    # 旧客单价先限定月份和有效状态，再对月份、订单号及实际参与计算的金额列整行去重。
    # 若先按订单号取首行，会丢掉首行无效的订单，也会合并金额不同的两行，改变分子和分母。
    columns = ["p.month", "o.order_id"]
    if calc["numerator"].get("adjust"):
        columns.append("o.商品金额")
        if rule["deduct_discount"]:
            columns.append("o.优惠金额")
        if rule["include_shipping"]:
            columns.append("o.运费")
    fields = ", ".join(columns)
    dedup = rule["deduplicate"]
    select = ("DISTINCT " if dedup else "") + fields
    group = ""
    if projection:
        select = fields + (", MIN(o.rowid)" if dedup else ", o.rowid") + " AS source_row"
        group = " GROUP BY " + fields if dedup else ""
    return (f"WITH eligible AS (SELECT {select} FROM orders o JOIN audit_periods p "
            f"ON substr(o.{rule['time_field']},1,7)=p.month WHERE p.month IN ({dates}) "
            f"AND o.订单状态 IN ({states}){group})")


def aggregate(part, expression, distinct):
    if part["type"] == "sum":
        return f"SUM({expression})"
    return f"COUNT({'DISTINCT ' if distinct else ''}{expression})"


def value_sql(calc, expressions, distinct):
    values = [aggregate(part, expr, distinct) for part, expr in zip(parts(calc), expressions)]
    if len(values) == 1:
        return values[0]
    return f"1.0 * {values[0]} / NULLIF({values[1]}, 0)"


def projection(cte, source, bucket, entity, row, parent, calc, expressions, distinct, lineage):
    """Credit a distinct key to its first participating row. Ratios use the full group denominator."""
    numerator, *denominator = parts(calc)
    fields = [f"{bucket} AS bucket", f"{entity} AS entity", f"{row} AS pos", f"{parent} AS parent",
              f"{expressions[0]} AS n"]
    if denominator:
        fields.append(f"{expressions[1]} AS d")
    sql = cte + ", projected AS (SELECT " + ", ".join(fields) + " " + source + ")"
    if numerator["type"] == "sum":
        contribution = "n"
    else:
        first = " AND ROW_NUMBER() OVER (PARTITION BY bucket,n ORDER BY pos,parent)=1" if distinct else ""
        contribution = f"CASE WHEN n IS NOT NULL{first} THEN 1 ELSE 0 END"
    sql += f", credited AS (SELECT *, {contribution} AS credit FROM projected)"
    if denominator:
        total = aggregate(denominator[0], "d", distinct)
        sql += f", totals AS (SELECT bucket, {total} AS total FROM projected GROUP BY bucket)"
        source = "credited JOIN totals USING(bucket)"
        contribution = "1.0 * credit / NULLIF(total, 0)"
    else:
        source, contribution = "credited", "credit"
    if lineage:
        return sql + f" SELECT bucket,pos,parent,{contribution} FROM {source}"
    return sql + f" SELECT bucket,entity,SUM({contribution}) AS value FROM {source} GROUP BY bucket,entity"
