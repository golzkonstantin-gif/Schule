# Erzeugt Symbol-PNGs (Noto Color Emoji) für die Rollenkarten – damit sie in Word und PDF gleich aussehen.
import sys
from PIL import Image, ImageDraw, ImageFont
F = ImageFont.truetype("/usr/share/fonts/truetype/noto/NotoColorEmoji.ttf", 109)
ICONS = {
  "richter": "⚖️", "buergermeister": "🏛️", "kaufleute": "📦", "besucher": "🧳", "lehrer": "📚",
  "reich": "💎", "soldat": "⚔️", "wache": "🏰", "arzt": "🩺", "jung": "🎓", "schiffer": "⛵", "kompass": "🧭", "brille": "👓", "theater": "🎭", "brief": "✉️", "buch": "📖", "laptop": "💻",
  "anker": "⚓", "spur": "👣", "fragen": "❓", "suche": "🔍", "auftrag": "📋", "zeit": "⏱️",
  "praes": "🎤", "tipp": "💡", "ki": "🤖", "check": "✅",
  "kalender": "🕯️", "essen": "🍪", "spiel": "🎲", "tanz": "💃", "musik": "🎵", "baum": "🎄", "stift": "✏️", "gruppe": "👥",
}
for name, ch in ICONS.items():
    im = Image.new("RGBA", (160, 160), (0, 0, 0, 0))
    ImageDraw.Draw(im).text((8, 8), ch, font=F, embedded_color=True)
    bb = im.getbbox(); im = im.crop(bb)
    s = max(im.size); sq = Image.new("RGBA", (s, s), (0, 0, 0, 0)); sq.paste(im, ((s - im.size[0]) // 2, (s - im.size[1]) // 2))
    sq.resize((128, 128), Image.LANCZOS).save(f"icons/{name}.png")
print("ok", len(ICONS))
