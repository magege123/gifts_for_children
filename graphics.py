# graphics.py
"""小学数学常用图形 SVG 模板库"""

_HEAD = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 300 200" width="300" height="200">'
_TAIL = '</svg>'

def _wrap(inner: str) -> str:
    return _HEAD + inner + _TAIL

SVG_TEMPLATES = {
    "cube": _wrap(
        '<polygon points="80,70 130,30 230,30 180,70" fill="#e0e7ff" stroke="#4338ca" stroke-width="2"/>'
        '<polygon points="180,70 230,30 230,130 180,170" fill="#c7d2fe" stroke="#4338ca" stroke-width="2"/>'
        '<rect x="80" y="70" width="100" height="100" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "cuboid": _wrap(
        '<polygon points="60,80 110,40 250,40 200,80" fill="#e0e7ff" stroke="#4338ca" stroke-width="2"/>'
        '<polygon points="200,80 250,40 250,130 200,170" fill="#c7d2fe" stroke="#4338ca" stroke-width="2"/>'
        '<rect x="60" y="80" width="140" height="90" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "cylinder": _wrap(
        '<ellipse cx="150" cy="55" rx="60" ry="18" fill="#e0e7ff" stroke="#4338ca" stroke-width="2"/>'
        '<path d="M90 55 L90 145 A60 18 0 0 0 210 145 L210 55" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
        '<ellipse cx="150" cy="145" rx="60" ry="18" fill="none" stroke="#4338ca" stroke-width="2" stroke-dasharray="5 4"/>'
    ),
    "cone": _wrap(
        '<ellipse cx="150" cy="150" rx="70" ry="20" fill="#e0e7ff" stroke="#4338ca" stroke-width="2"/>'
        '<path d="M150 30 L80 150 A70 20 0 0 0 220 150 Z" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "sphere": _wrap(
        '<circle cx="150" cy="100" r="70" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
        '<ellipse cx="150" cy="100" rx="70" ry="24" fill="none" stroke="#c7d2fe" stroke-width="1.5"/>'
        '<path d="M150 30 A70 70 0 0 0 150 170" fill="none" stroke="#c7d2fe" stroke-width="1.5"/>'
    ),
    "square": _wrap(
        '<rect x="90" y="50" width="120" height="120" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "rectangle": _wrap(
        '<rect x="60" y="70" width="180" height="90" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "triangle": _wrap(
        '<polygon points="150,40 60,160 240,160" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "circle": _wrap(
        '<circle cx="150" cy="100" r="70" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    # === 以下是新增的图形 ===
    "parallelogram": _wrap(
        '<polygon points="80,140 120,60 220,60 180,140" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "trapezoid": _wrap(
        '<polygon points="110,140 70,60 230,60 190,140" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "diamond": _wrap(
        '<polygon points="150,40 240,100 150,160 60,100" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
    ),
    "front_view": _wrap(
        '<rect x="90" y="100" width="40" height="40" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
        '<rect x="130" y="100" width="40" height="40" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
        '<rect x="170" y="100" width="40" height="40" fill="#eef2ff" stroke="#4338ca" stroke-width="2"/>'
        '<rect x="130" y="60" width="40" height="40" fill="#e0e7ff" stroke="#4338ca" stroke-width="2"/>'
    ),
}

_KEYWORD_RULES = [
    (("正方体", "立方体"), "cube"),
    (("长方体",), "cuboid"),
    (("圆柱",), "cylinder"),
    (("圆锥",), "cone"),
    (("球",), "sphere"),
    (("平行四边形",), "parallelogram"), # 新增
    (("梯形",), "trapezoid"),           # 新增
    (("菱形",), "diamond"),             # 新增
    (("三角形",), "triangle"),
    (("正方形",), "square"),
    (("长方形", "矩形"), "rectangle"),
    (("圆",), "circle"),
]

def pick_template(text: str) -> str:
    if not text:
        return ""
    # 遍历规则，进行关键词匹配
    for kws, key in _KEYWORD_RULES:
        for kw in kws:
            if kw in text:
                return SVG_TEMPLATES.get(key, "")
    return ""