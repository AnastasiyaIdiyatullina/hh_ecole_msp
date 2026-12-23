#!/usr/bin/env python3
"""Товарный YML-фид курсов Академии Эколь (Казахстан).
Запуск: python3 make_feed.py [домен] [папка]     по умолчанию ecole.kz и текущая папка
Результат: feed_<домен>.xml и feed_<домен>.xlsx (таблица для проверки, нужен openpyxl).
Курсы с пометкой «Программа дорабатывается» (без цены на странице) идут с available="false".
Ещё собирается feed_<домен>_meta.xml (RSS для каталога Meta) и папка img_<домен> с квадратными
картинками 1080x1080: обложки на сайте меньше 500x500. Адрес картинок задаёт PUBLIC.
Файлы переписываются, только если данные изменились. Если страницы не читаются или курсов стало
заметно меньше, скрипт завершается с ошибкой и оставляет прежний фид."""
import os, re, sys, json, io, hashlib, html, time, datetime, urllib.request
from concurrent.futures import ThreadPoolExecutor
from xml.sax.saxutils import escape

DOMAIN = sys.argv[1] if len(sys.argv) > 1 else 'ecole.kz'
OUT = sys.argv[2] if len(sys.argv) > 2 else '.'
BASE = 'https://' + DOMAIN
PUBLIC = 'https://anastasiyaidiyatullina.github.io/hh_ecole_msp'   # где опубликована папка docs
SCHOOLS = ['cosmetology-school', 'massage-school', 'manicure-school', 'browmaker-lashmaker', 'makeup-school',
           'barber-school', 'tatu-i-permanent', 'style-school', 'sewing-school', 'beauty-marketing']
# Карточки для A/B-теста: курс идёт в фид Meta вторым товаром (id + «-card») с готовой картинкой docs/cards_almaty/<имя>.jpg
CARDS = {'almaty.ecole.kz': {
    '7000003': 'makeup', '36bdea1d-5236-b6cd-33e8-6a2708ae6b68': 'manicure', '21726141-db1d-0117-0d59-6a905807b4ff': 'lashmaker',
    'acda0fc5-a29e-11d4-1b5f-631841d8c95d': 'massage', 'abc9fe22-650b-0ffe-45d1-68dd55138d66': 'cosmetologist',
    'c92e582f-9c91-5cc8-5255-693305ef2395': 'hairdresser'}}
BUNDLE = 'programm-beauty-specialist'   # абонемент: одна и та же страница во всех школах

def get(url):
    for n in range(3):
        try:
            rq = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(rq, timeout=40) as r:
                return r.read().decode('utf8', 'replace')
        except Exception:
            if n == 2: raise
            time.sleep(2)

def clean(s):
    return re.sub(r'\s+', ' ', html.unescape(re.sub(r'<[^>]+>', ' ', s or ''))).strip()

def first(text, *patterns):
    for p in patterns:
        m = re.search(p, text, re.S)
        if m and clean(m.group(1)): return clean(m.group(1))
    return ''

def num(s): return int(re.sub(r'\D', '', s) or 0)

def parse(url):
    t = get(url); path = url[len(BASE) + 1:]; school, slug = path.split('/')
    b = t[t.find('uc-accept-city'):]
    ld = json.loads(re.search(r"ld\+json'?\"?>(.*?)</script>", t, re.S).group(1), strict=False)['@graph']
    course = next(x for x in ld if x['@type'] == 'Course')
    crumbs = next(x for x in ld if x['@type'] == 'BreadcrumbList')['itemListElement']
    offers = {('full' if 'Полная' in o['name'] else 'month'): num(str(o['price']).split('.')[0]) for o in course['offers']}
    shown = num(first(b, r'class="cost-value">(.*?)</div>', r'bottom_price__main__cols__full__cost">(.*?)</div>'))
    pic = first(b, r'prof_cover_img__images"[^>]*>\s*<img src="([^"]+)"', r'<div class="cover">\s*<img src="([^"]+)"',
                r'(/files/[^"\'()\s]+_thumbs/1280x720\.\w+)', r'ep-hero__bg"><img src="([^"]+)"')
    return dict(
        id=first(t, r"'course_id': '([^']*)'"), name=first(t, r"'course_name': '([^']*)'"), url=url, path=path,
        school_id=school, school=html.unescape(crumbs[1]['name']), is_prof=slug.startswith('programm-'), bundle=slug == BUNDLE,
        price=num(first(t, r"'price': '([^']*)'")), price_ld=offers.get('full', 0), price_shown=shown,
        old=num(first(b, r'class="cost-old-value">(.*?)</div>', r'bottom_price__main__cols__full__subtext">(.*?)</div>',
                      r'help-center__content__price__item__cost__old">(.*?)</div>')),
        month=num(first(b, r'class="credit-value">(.*?)</div>', r'bottom_price__main__cols__credit__cost">(.*?)</div>')) or offers.get('month', 0),
        months=num(first(b, r'class="credit-old-value">(.*?)</div>', r'cols__credit__subtext">(.*?)</div>')),
        hours=first(b[:0] if slug == BUNDLE else b, r'(\d+(?:[.,]\d+)?) (?:ак\. ?|академическ\w+ )час'),
        term=first(b, r'spec-subtitle">([^<]*?(?:месяц|недел|дн)[^</]*)', r'<li>([^<]*?) — время на прохождение',
                   r'продолжительность прохождения курса\s*<b>(.*?)</b>'),
        text=first(b, r'class="prof_cover__text">(.*?)</div>', r'class="page-description">(.*?)</div>',
                   r'class="description-container">.*?<span>(.*?)</span>') or html.unescape(course['description']),
        pic=pic, wip='Программа курса в данный момент дорабатывается' in b,
        closed='учебный центр в вашем городе не работает' in t)

def table(rows, path):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        return print('openpyxl не установлен, таблица пропущена')
    wb = Workbook(); ws = wb.active; ws.title = 'Фид'
    cols = [('ID', 38), ('Категория', 30), ('Название', 52), ('Цена, ₸', 12), ('Старая цена, ₸', 15), ('Скидка', 9),
            ('Рассрочка, ₸/мес', 17), ('Ак. часы', 10), ('Срок', 14), ('Доступен', 11), ('Ссылка', 62), ('Картинка', 62)]
    ws.append([c for c, _ in cols])
    for i, r in enumerate(rows, 2):
        ws.append([r['id'], r['school'], r['title'], r['price'], r['old'] or None, round(1 - r['price'] / r['old'], 2) if r['old'] else None, r['month'] or None,
                   float(r['hours'].replace(',', '.')) if r['hours'] else None, r['term'], 'нет' if r['wip'] else 'да', r['url'], r['picture']])
        for c in 'DEG': ws[f'{c}{i}'].number_format = '#,##0'
        ws[f'F{i}'].number_format = '0%'
        for c in 'KL': ws[f'{c}{i}'].hyperlink = ws[f'{c}{i}'].value or None; ws[f'{c}{i}'].font = Font(color='0563C1', underline='single')
        if r['wip']:
            for c in 'ABCDEFGHIJ': ws[f'{c}{i}'].fill = PatternFill('solid', fgColor='FFF2CC')
    for c, (_, w) in zip(ws[1], cols):
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='5B3A6B'); c.alignment = Alignment(vertical='center', wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[1].height = 32; ws.freeze_panes = 'D2'; ws.auto_filter.ref = ws.dimensions
    wb.save(path)

def square(url, folder):
    """Обложка целиком на размытом фоне из неё же. Имя файла зависит от исходной картинки."""
    from PIL import Image, ImageFilter
    path = os.path.join(folder, hashlib.md5(url.encode()).hexdigest()[:16] + '.jpg')
    if not os.path.exists(path):
        rq = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
        src = Image.open(io.BytesIO(urllib.request.urlopen(rq, timeout=40).read())).convert('RGBA')
        im = Image.new('RGB', src.size, 'white'); im.paste(src, mask=src.getchannel('A'))
        S = 1080; w, h = im.size
        k = S / min(w, h); bg = im.resize((max(S, round(w * k)), max(S, round(h * k))))
        x, y = (bg.width - S) // 2, (bg.height - S) // 2
        bg = bg.crop((x, y, x + S, y + S)).filter(ImageFilter.GaussianBlur(45))
        k = S / max(w, h); fg = im.resize((round(w * k), round(h * k)), Image.LANCZOS)
        bg.paste(fg, ((S - fg.width) // 2, (S - fg.height) // 2)); bg.save(path, quality=88)
    return os.path.basename(path)

def meta(rows, name):
    folder = os.path.join(OUT, 'img_' + DOMAIN.replace('.', '_')); os.makedirs(folder, exist_ok=True)
    with ThreadPoolExecutor(6) as ex: pics = list(ex.map(lambda r: square(r['picture'], folder), rows))
    x = ['<?xml version="1.0" encoding="UTF-8"?>', '<rss version="2.0" xmlns:g="http://base.google.com/ns/1.0">', '  <channel>',
         '    <title>Академия Эколь</title>', f'    <link>{BASE}</link>', '    <description>Курсы Академии красоты Эколь</description>']
    cards = CARDS.get(DOMAIN, {})
    items = [(r, r['id'], f'{os.path.basename(folder)}/{pic}', '') for r, pic in zip(rows, pics)]
    items += [(r, r['id'] + '-card', f"cards_almaty/{cards[r['id']]}.jpg", 'AB карточка') for r in rows if r['id'] in cards]
    for r, item_id, pic, variant in items:
        sale = r['old'] > r['price']
        f = [('id', item_id), ('title', r['title'][:200]), ('description', r['text'][:5000]),
             ('availability', 'out of stock' if r['wip'] else 'in stock'), ('condition', 'new'),
             ('price', f"{r['old'] if sale else r['price']} KZT")] + ([('sale_price', f"{r['price']} KZT")] if sale else []) + [
             ('link', r['url']), ('image_link', f'{PUBLIC}/{pic}'), ('brand', 'Академия Эколь'),
             ('product_type', r['school']), ('custom_label_0', 'Абонемент' if r['bundle'] else 'Профессия' if r['is_prof'] else 'Курс')]
        if r['month']: f.append(('custom_label_1', f"{r['month']} ₸/мес"))
        if variant: f.append(('custom_label_2', variant))
        x += ['    <item>'] + [f'      <g:{k}>{escape(v)}</g:{k}>' for k, v in f] + ['    </item>']
    text = '\n'.join(x + ['  </channel>', '</rss>', ''])
    path = name + '_meta.xml'
    if not os.path.exists(path) or open(path, encoding='utf8').read() != text:
        open(path, 'w', encoding='utf8').write(text); print('обновлён', path)

def safe_parse(url):
    for n in range(3):   # сайт иногда отдаёт страницу без данных курса: пробуем ещё раз
        try:
            r = parse(url)
            if not r['id'] or not r['name'] or not r['price']: raise ValueError('нет id, названия или цены')
            if r['price'] != r['price_ld'] or r['price_shown'] not in (0, r['price']): raise ValueError('цены на странице расходятся')
            return r
        except Exception as e:
            if n == 2: print(f'ПРОПУСК {url}: {e!r}')
            else: time.sleep(3)

def main():
    urls = [u for u in re.findall(r'<loc>\s*([^<\s]+)', get(BASE + '/sitemap.xml'))
            if u.startswith(BASE + '/') and u.count('/') == 4 and u.split('/')[3] in SCHOOLS]
    with ThreadPoolExecutor(8) as ex: rows = [r for r in ex.map(safe_parse, dict.fromkeys(urls)) if r]
    seen, out = set(), []
    for r in sorted(rows, key=lambda r: (not (r['bundle'] and r['school_id'] == 'manicure-school'), SCHOOLS.index(r['school_id']), not r['is_prof'], r['path'])):
        if r['bundle']: r['school_id'], r['school'] = 'bundle', 'Абонементы'
        if r['id'] in seen or not r['price']: continue
        seen.add(r['id']); out.append(r)
    if out and out[0]['bundle']: out.append(out.pop(0))
    cats = {}
    for r in out: r['cat'] = cats.setdefault(r['school'], len(cats) + 1)
    now = datetime.datetime.now().astimezone().isoformat(timespec='seconds')
    x = ['<?xml version="1.0" encoding="UTF-8"?>', f'<yml_catalog date="{now}">', '  <shop>',
         '    <name>Академия Эколь</name>', '    <company>Академия красоты Эколь</company>', f'    <url>{BASE}</url>',
         '    <currencies>', '      <currency id="KZT" rate="1"/>', '    </currencies>', '    <categories>']
    x += [f'      <category id="{i}">{escape(n)}</category>' for n, i in cats.items()] + ['    </categories>', '    <offers>']
    for r in out:
        r['title'] = ('Профессия «%s»' % r['name']) if r['is_prof'] and not r['bundle'] else r['name']
        r['picture'] = BASE + r['pic'] if r['pic'].startswith('/') else r['pic']
        def tag(n, v): x.append(f'        <{n}>{escape(str(v))}</{n}>')
        def par(n, v, unit=''):
            if v: x.append(f'        <param name="{n}"{unit}>{escape(str(v))}</param>')
        x.append(f'      <offer id="{escape(r["id"])}" available="{"false" if r["wip"] else "true"}">')
        tag('name', r['title']); tag('url', r['url']); tag('price', r['price'])
        if r['old'] > r['price']: tag('oldprice', r['old'])
        tag('currencyId', 'KZT'); tag('categoryId', r['cat'])
        if r['picture']: tag('picture', r['picture'])
        tag('vendor', 'Академия Эколь'); tag('description', r['text'][:2900])
        par('Тип', 'Абонемент' if r['bundle'] else 'Профессия' if r['is_prof'] else 'Курс')
        par('Академические часы', r['hours']); par('Срок обучения', r['term'])
        par('Платёж в рассрочку', r['month'], ' unit="₸/мес"'); par('Срок рассрочки', r['months'], ' unit="мес"')
        x.append('      </offer>')
    x += ['    </offers>', '  </shop>', '</yml_catalog>', '']
    name = os.path.join(OUT, 'feed_' + DOMAIN.replace('.', '_'))
    xml, prev = '\n'.join(x), ''
    if os.path.exists(name + '.xml'): prev = open(name + '.xml', encoding='utf8').read()
    if len(out) < max(1, 0.9 * prev.count('<offer ')):
        sys.exit(f'Собрано {len(out)} офферов, было {prev.count("<offer ")}: фид не перезаписан')
    strip = lambda s: re.sub(r'<yml_catalog date="[^"]*">', '', s)
    meta(out, name)
    if strip(xml) == strip(prev): return print(f'{len(out)} офферов, изменений нет')
    open(name + '.xml', 'w', encoding='utf8').write(xml)
    table(out, name + '.xlsx')
    print(f'{len(urls)} страниц → {len(out)} офферов, {len(cats)} категорий → {name}.xml')

main()
