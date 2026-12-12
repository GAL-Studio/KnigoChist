from PIL import Image, ImageDraw

size = 256
img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
draw = ImageDraw.Draw(img)

# Синий закруглённый фон
draw.rounded_rectangle((12, 12, 244, 244), radius=48, fill="#1565c0")

# Белая раскрытая книга
draw.rounded_rectangle((46, 62, 124, 194), radius=10, fill="#ffffff")
draw.rounded_rectangle((132, 62, 210, 194), radius=10, fill="#f5f9ff")
draw.rectangle((122, 66, 134, 192), fill="#0d47a1")

# Строчки текста на страницах
for y in (88, 112, 136, 160):
    draw.rectangle((62, y, 112, y + 8), fill="#90caf9")
    draw.rectangle((144, y, 194, y + 8), fill="#90caf9")

# Золотая искра очистки в правом верхнем углу
spark = [(196, 34), (204, 58), (228, 66), (204, 74), (196, 98), (188, 74), (164, 66), (188, 58)]
draw.polygon(spark, fill="#ffd54f")

img.save("knigochist.ico", format="ICO", sizes=[(256, 256), (128, 128), (64, 64), (32, 32), (16, 16)])
print("Иконка knigochist.ico успешно создана!")
