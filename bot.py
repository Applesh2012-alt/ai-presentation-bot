
import os
import json
import asyncio
import requests
import random
from dotenv import load_dotenv
from groq import Groq
from aiogram import Bot, Dispatcher, types, F
from aiogram.filters import Command
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

load_dotenv()
client = Groq(api_key=os.getenv("GROQ_API_KEY"))
bot = Bot(token=os.getenv("TELEGRAM_TOKEN"))
dp = Dispatcher()

async def get_presentation_data(user_text):
    print(f"🤖 Генерирую контент для: {user_text}")
    prompt = f"""
    Анализируй запрос: "{user_text}".
    Создай структуру презентации. Обязательно подпиши "Подготовил: Азизбек", если не указано иное.
    JSON:
    {{
      "title": "Заголовок",
      "author": "Подготовил: Азизбек",
      "slides": [
        {{"h": "Заголовок слайда", "t": "Текст слайда (3-4 предложения)", "img_keyword": "keyword"}}
      ]
    }}
    """
    completion = client.chat.completions.create(
        messages=[{"role": "user", "content": prompt}],
        model="llama-3.3-70b-versatile",
        response_format={"type": "json_object"}
    )
    return json.loads(completion.choices[0].message.content)

# --- БИБЛИОТЕКА ДИЗАЙНОВ ---

def apply_style_minimal(slide, s, accent, prs_width, prs_height):
    """Стиль 1: Минимализм (Текст слева, фото справа)"""
    h_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(12), Inches(1))
    hp = h_box.text_frame.paragraphs[0]
    hp.text = s['h']
    hp.font.size, hp.font.bold, hp.font.color.rgb = Pt(36), True, accent
    
    t_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(6.5), Inches(4.5))
    t_box.text_frame.word_wrap = True
    tp = t_box.text_frame.paragraphs[0]
    tp.text = s['t']
    tp.font.size, tp.font.color.rgb = Pt(22), RGBColor(60, 60, 60)

    try:
        img_url = f"https://loremflickr.com/800/600/{s['img_keyword']}"
        resp = requests.get(img_url, timeout=5)
        if resp.status_code == 200:
            with open("temp.jpg", "wb") as f: f.write(resp.content)
            slide.shapes.add_picture("temp.jpg", Inches(7.5), Inches(2), width=Inches(5.3))
    except: pass

def apply_style_modern_dark(slide, s, accent, prs_width, prs_height):
    """Стиль 2: Темный модерн (Фото слева, текст в карточке справа)"""
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs_width, prs_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(30, 30, 35)

    try:
        img_url = f"https://loremflickr.com/800/800/{s['img_keyword']}"
        resp = requests.get(img_url, timeout=5)
        if resp.status_code == 200:
            with open("temp.jpg", "wb") as f: f.write(resp.content)
            slide.shapes.add_picture("temp.jpg", Inches(0.5), Inches(1), height=Inches(5.5))
    except: pass

    h_box = slide.shapes.add_textbox(Inches(6.5), Inches(1), Inches(6), Inches(1))
    hp = h_box.text_frame.paragraphs[0]
    hp.text = s['h']
    hp.font.size, hp.font.bold, hp.font.color.rgb = Pt(34), True, RGBColor(255, 255, 255)

    t_box = slide.shapes.add_textbox(Inches(6.5), Inches(2.2), Inches(6), Inches(4))
    tp = t_box.text_frame.paragraphs[0]
    tp.text = s['t']
    tp.font.size, tp.font.color.rgb = Pt(18), RGBColor(200, 200, 200)

def apply_style_top_image(slide, s, accent, prs_width, prs_height):
    """Стиль 3: Акцент сверху (Фото узкое сверху, текст снизу)"""
    try:
        img_url = f"https://loremflickr.com/1200/400/{s['img_keyword']}"
        resp = requests.get(img_url, timeout=5)
        if resp.status_code == 200:
            with open("temp.jpg", "wb") as f: f.write(resp.content)
            slide.shapes.add_picture("temp.jpg", 0, 0, width=prs_width, height=Inches(3))
    except: pass

    h_box = slide.shapes.add_textbox(Inches(1), Inches(3.5), Inches(11), Inches(1))
    hp = h_box.text_frame.paragraphs[0]
    hp.text = s['h']
    hp.font.size, hp.font.bold, hp.font.color.rgb = Pt(40), True, accent

    t_box = slide.shapes.add_textbox(Inches(1), Inches(4.7), Inches(11), Inches(2.5))
    tp = t_box.text_frame.paragraphs[0]
    tp.text = s['t']
    tp.font.size, tp.font.color.rgb = Pt(20), RGBColor(40, 40, 40)

# --- ГЛАВНАЯ ФУНКЦИЯ СОЗДАНИЯ ---

def create_pptx(data, filename):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    
    # Выбираем случайную тему для ВСЕЙ презентации
    style_choice = random.choice(['minimal', 'dark', 'top_img'])
    accent = random.choice([RGBColor(0, 120, 215), RGBColor(230, 50, 50), RGBColor(0, 150, 100)])

    # Титульный слайд
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    t_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(11.3), Inches(2))
    p = t_box.text_frame.paragraphs[0]
    p.text = data.get('title', 'Презентация').upper()
    p.font.size, p.font.bold = Pt(54), True
    
    auth_box = slide.shapes.add_textbox(Inches(1), Inches(4.5), Inches(11.3), Inches(1))
    ap = auth_box.text_frame.paragraphs[0]
    ap.text = data.get('author', 'Подготовил Азизбек')
    ap.font.size, ap.font.color.rgb = Pt(24), accent

    # Контентные слайды
    for s in data['slides']:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if style_choice == 'minimal':
            apply_style_minimal(slide, s, accent, prs.slide_width, prs.slide_height)
        elif style_choice == 'dark':
            apply_style_modern_dark(slide, s, accent, prs.slide_width, prs.slide_height)
        else:
            apply_style_top_image(slide, s, accent, prs.slide_width, prs.slide_height)

    prs.save(filename)

@dp.message()
async def handle_message(message: types.Message):
    if message.text and "презентацию" in message.text.lower():
        status = await message.reply("🎨 Выбираю случайный стиль дизайна и генерирую слайды...")
        try:
            data = await get_presentation_data(message.text)
            filename = f"res_{message.chat.id}.pptx"
            create_pptx(data, filename)
            await bot.send_document(message.chat.id, types.FSInputFile(filename), caption="✨ Готово! Каждый раз — новый дизайн.")
            os.remove(filename)
        except Exception as e:
            await message.answer(f"Ошибка: {e}")

async def main():
    print("🚀 Бот с мульти-дизайном запущен!")
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())