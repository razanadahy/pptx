from enum import Enum


class AnimationType(str, Enum):
    FADE_IN = "fade_in"
    SLIDE_IN = "slide_in"
    FLY_IN = "fly_in"
    ZOOM_IN = "zoom_in"
    BOUNCE_IN = "bounce_in"
    ROTATE_IN = "rotate_in"
    TYPEWRITER = "typewriter"
    APPEAR = "appear"
    DISSOLVE = "dissolve"
    WIPE = "wipe"


class AnimationDirection(str, Enum):
    LEFT = "left"
    RIGHT = "right"
    TOP = "top"
    BOTTOM = "bottom"
    TOP_LEFT = "top_left"
    TOP_RIGHT = "top_right"
    BOTTOM_LEFT = "bottom_left"
    BOTTOM_RIGHT = "bottom_right"


class AnimationTrigger(str, Enum):
    ON_CLICK = "on_click"
    AUTO = "auto"
    WITH_PREVIOUS = "with_previous"
    AFTER_PREVIOUS = "after_previous"


class ShapeType(str, Enum):
    RECTANGLE = "rectangle"
    CIRCLE = "circle"
    OVAL = "oval"
    TRIANGLE = "triangle"
    ARROW = "arrow"
    STAR = "star"
    PENTAGON = "pentagon"
    HEXAGON = "hexagon"
    DIAMOND = "diamond"
    ROUNDED_RECTANGLE = "rounded_rectangle"
    LINE = "line"
    CONNECTOR = "connector"


class SlideLayout(str, Enum):
    TITLE = "title"
    TITLE_CONTENT = "title_content"
    CONTENT = "content"
    BLANK = "blank"
    TWO_CONTENT = "two_content"
    COMPARISON = "comparison"
    PICTURE_CAPTION = "picture_caption"
    SECTION_HEADER = "section_header"
    TITLE_ONLY = "title_only"


class TextAlignment(str, Enum):
    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"
    JUSTIFY = "justify"


class LineStyle(str, Enum):
    SOLID = "solid"
    DASHED = "dashed"
    DOTTED = "dotted"
    DASH_DOT = "dash_dot"
    DASH_DOT_DOT = "dash_dot_dot"


class SlideTransition(str, Enum):
    FADE = "fade"
    PUSH = "push"
    SLIDE = "slide"
    WIPE = "wipe"
    CUT = "cut"
    COVER = "cover"
    UNCOVER = "uncover"
    DISSOLVE = "dissolve"
    ZOOM = "zoom"
    SPLIT = "split"


class FontFamily(str, Enum):
    ARIAL = "Arial"
    CALIBRI = "Calibri"
    TIMES_NEW_ROMAN = "Times New Roman"
    HELVETICA = "Helvetica"
    VERDANA = "Verdana"
    GEORGIA = "Georgia"
    COMIC_SANS = "Comic Sans MS"
    IMPACT = "Impact"
    TREBUCHET = "Trebuchet MS"
    TAHOMA = "Tahoma"


class ImageFormat(str, Enum):
    JPEG = "jpeg"
    PNG = "png"
    GIF = "gif"
    BMP = "bmp"
    WEBP = "webp"


class PresentationTheme(str, Enum):
    OFFICE = "office"
    MODERN = "modern"
    CLASSIC = "classic"
    MINIMAL = "minimal"
    CREATIVE = "creative"
    PROFESSIONAL = "professional"
    COLORFUL = "colorful"