"""
Style-related functions for Word Document Server.
"""
from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE
from docx.styles.styles import StyleFactory


def get_style_by_name(doc, style_name):
    """Return a style by its exact XML name, bypassing python-docx's name mapping.

    python-docx translates UI names such as "Heading 1" into the internal name
    "heading 1" before looking them up. Documents produced by LibreOffice or by
    older Word versions often store the style as "Heading 1" with a capital H,
    so ``doc.styles["Heading 1"]`` raises KeyError even though the style exists.
    Looking the style up by its raw ``w:name`` value avoids that, and prevents
    the duplicate "heading 1" style that the old fallback created.
    """
    styles_el = doc.styles._element
    style_el = styles_el.get_by_name(style_name)
    if style_el is None and style_name != style_name.lower():
        style_el = styles_el.get_by_name(style_name.lower())
    return StyleFactory(style_el) if style_el is not None else None


def ensure_heading_style(doc):
    """
    Ensure Heading styles exist in the document without creating duplicates.
    
    Args:
        doc: Document object
    """
    for i in range(1, 10):  # Create Heading 1 through Heading 9
        style_name = f'Heading {i}'
        if get_style_by_name(doc, style_name) is not None:
            continue
        # Create the style if it doesn't exist
        try:
            style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
            if i == 1:
                style.font.size = Pt(16)
                style.font.bold = True
            elif i == 2:
                style.font.size = Pt(14)
                style.font.bold = True
            else:
                style.font.size = Pt(12)
                style.font.bold = True
        except Exception:
            # If style creation fails, we'll just use default formatting
            pass


def ensure_table_style(doc):
    """
    Ensure Table Grid style exists in the document.
    
    Args:
        doc: Document object
    """
    try:
        # Try to access the style to see if it exists
        style = doc.styles['Table Grid']
    except KeyError:
        # If style doesn't exist, we'll handle it at usage time
        pass


def create_style(doc, style_name, style_type, base_style=None, font_properties=None, paragraph_properties=None):
    """
    Create a new style in the document.
    
    Args:
        doc: Document object
        style_name: Name for the new style
        style_type: Type of style (WD_STYLE_TYPE)
        base_style: Optional base style to inherit from
        font_properties: Dictionary of font properties (bold, italic, size, name, color)
        paragraph_properties: Dictionary of paragraph properties (alignment, spacing)
        
    Returns:
        The created style
    """
    from docx.shared import Pt, RGBColor

    def _apply_font_properties(font, props):
        if 'bold' in props:
            font.bold = props['bold']
        if 'italic' in props:
            font.italic = props['italic']
        if 'size' in props and props['size'] is not None:
            font.size = Pt(props['size'])
        if 'name' in props and props['name']:
            font.name = props['name']
        if 'color' in props and props['color'] is not None:
            color_map = {
                'red': RGBColor(255, 0, 0),
                'blue': RGBColor(0, 0, 255),
                'green': RGBColor(0, 128, 0),
                'yellow': RGBColor(255, 255, 0),
                'black': RGBColor(0, 0, 0),
                'gray': RGBColor(128, 128, 128),
                'grey': RGBColor(128, 128, 128),
                'white': RGBColor(255, 255, 255),
                'purple': RGBColor(128, 0, 128),
                'orange': RGBColor(255, 165, 0)
            }
            color_value = props['color']
            try:
                if isinstance(color_value, str) and color_value.lower() in color_map:
                    font.color.rgb = color_map[color_value.lower()]
                elif hasattr(color_value, 'rgb'):
                    font.color.rgb = color_value
                elif isinstance(color_value, str):
                    font.color.rgb = RGBColor.from_string(color_value.lstrip('#'))
                else:
                    font.color.rgb = color_value
            except Exception:
                font.color.rgb = RGBColor(0, 0, 0)

    # Resolve by raw w:name (get_by_id expects a styleId and silently falls
    # back to the default style, which was why nothing was ever created).
    existing = get_style_by_name(doc, style_name)
    if existing is not None:
        if font_properties:
            _apply_font_properties(existing.font, font_properties)
        if base_style:
            base = get_style_by_name(doc, base_style)
            if base is not None:
                existing.base_style = base
        if paragraph_properties:
            if 'alignment' in paragraph_properties:
                existing.paragraph_format.alignment = paragraph_properties['alignment']
            if 'spacing' in paragraph_properties:
                existing.paragraph_format.line_spacing = paragraph_properties['spacing']
        return existing

    # Create new style
    new_style = doc.styles.add_style(style_name, style_type)

    # Set base style if specified
    if base_style:
        base = get_style_by_name(doc, base_style)
        if base is None:
            try:
                base = doc.styles[base_style]
            except KeyError:
                base = None
        if base is not None:
            new_style.base_style = base

    if font_properties:
        _apply_font_properties(new_style.font, font_properties)

    # Set paragraph properties
    if paragraph_properties:
        if 'alignment' in paragraph_properties:
            new_style.paragraph_format.alignment = paragraph_properties['alignment']
        if 'spacing' in paragraph_properties:
            new_style.paragraph_format.line_spacing = paragraph_properties['spacing']

    return new_style
