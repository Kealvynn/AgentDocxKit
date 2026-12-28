"""Word style names shared by rendering, field inspection and source comparison."""

from agentdocxkit.domain.numbered import NUMBERED_BLOCKS

CODE_TABLE_STYLE = "ADK Code Table"
REFERENCES_HEADING = "ADK References Heading"
FRONT_ENTRY = "ADK Front Entry"
BODY_HEADING = "ADK Body Heading"
FRONT_HEADING = "ADK Front Heading"


COVER_LOGO = "ADK Cover Logo"
COVER_TITLE = "ADK Cover Title"
COVER_SUBTITLE = "ADK Cover Subtitle"
COVER_FIELD = "ADK Cover Field"
CONTENTS_TITLE = "ADK Contents Title"
FIGURE = "ADK Figure"
TABLE_TEXT = "ADK Table Text"
EQUATION = "ADK Equation"
QUOTE = "ADK Quote"
LIST = "ADK List"
CODE = "ADK Code"
REFERENCES = "ADK References"


def heading_style(block, front):
    include = block.in_toc(front=front)
    if front:
        prefix = FRONT_ENTRY if include else FRONT_HEADING
    else:
        prefix = "Heading" if include else BODY_HEADING
    return f"{prefix} {block.level}"


def paragraph_roles(styles):
    roles = {kind.caption_style: kind.caption_style for kind in NUMBERED_BLOCKS.values() if kind.caption_style}
    for prefix in ("Heading", BODY_HEADING, FRONT_ENTRY, FRONT_HEADING):
        for level in range(1, 10):
            name = f"{prefix} {level}"
            roles[name] = name
    for name in (REFERENCES_HEADING, REFERENCES, EQUATION, QUOTE, CODE, TABLE_TEXT):
        roles[name] = name
    roles[LIST] = "list"
    return {styles[name].style_id: role for name, role in roles.items() if name in styles}


def paragraph_role(depth: int, quoted: bool) -> str:
    return QUOTE if quoted else "list" if depth else "paragraph"


def paragraph_style(depth: int, quote: int = 0) -> str:
    return {QUOTE: QUOTE, "list": LIST, "paragraph": "Normal"}[paragraph_role(depth, bool(quote))]
