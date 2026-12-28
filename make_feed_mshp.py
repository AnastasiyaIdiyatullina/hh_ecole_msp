#!/usr/bin/env python3
"""Товарный YML-фид курсов МШП для городского сайта <город>.videoforme.ru (Яндекс Бизнес, Директ, VK).
Яндекс Бизнес не читает oldprice и param, поэтому формат и срок продублированы в описании.
Запуск: python3 make_feed_mshp.py [домен] [папка]     по умолчанию lipetsk.videoforme.ru и docs
Результат: feed_<домен>.xml и feed_<домен>.xlsx (таблица для проверки, нужен openpyxl).
Цена берётся со страницы курса и должна совпасть в разметке, в dataLayer и на самой странице.
Формат (онлайн/офлайн) и академические часы берутся с витрины школы.
Файлы переписываются, только если данные изменились. Если курсов стало заметно меньше,
скрипт завершается с ошибкой и оставляет прежний фид."""
import os, re, sys, json, html, time, datetime, urllib.request
from concurrent.futures import ThreadPoolExecutor
from xml.sax.saxutils import escape

DOMAIN = sys.argv[1] if len(sys.argv) > 1 else 'lipetsk.videoforme.ru'
OUT = sys.argv[2] if len(sys.argv) > 2 else 'docs'
BASE = 'https://' + DOMAIN
SCHOOLS = {'market_school': 'Школа маркетинга', 'designschool': 'Школа дизайна', 'computer-programming-school': 'Школа программирования',
           'psychology': 'Школа психологии', 'actors_school': 'Школа актёрского мастерства', 'business_school': 'Школа бизнеса',
           'photoschool': 'Фотошкола', 'tvschool': 'Школа телевидения'}

def get(url):
    for n in range(4):   # сайт иногда обрывает страницу без ошибки: проверяем, что она дошла целиком
        try:
            rq = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(rq, timeout=40) as r: t = r.read().decode('utf8', 'replace')
            if '</html>' in t or '</urlset>' in t: return t
            raise ValueError('страница пришла не полностью')
        except Exception:
            if n == 3: raise
            time.sleep(2 + 2 * n)

def clean(s): return re.sub(r'\s+', ' ', html.unescape(re.sub(r'<[^>]+>', ' ', s or ''))).replace(' .', '.').replace(' ,', ',').strip()

def first(text, *patterns):
    for p in patterns:
        m = re.search(p, text, re.S)
        if m and clean(m.group(1)): return clean(m.group(1))
    return ''

def shorten(facts, text, limit):
    """Краткое описание для Яндекс Бизнеса: формат и срок, затем начало текста по целым словам."""
    s = f'{facts} {text}'
    return s if len(s) <= limit else s[:limit - 1].rsplit(' ', 1)[0].rstrip(' ,;:—-.') + '…'

def num(s): return int(re.sub(r'\D', '', s) or 0)

def showcase(school):
    """Витрина школы: формат и часы по каждому курсу, название школы."""
    t = get(f'{BASE}/{school}'); info = {}
    for c in re.split(r'<a href="(?=[^"]+"\s+class="courses_list_item )', t)[1:]:
        tags = [clean(x) for x in re.findall(r'<div>([^<]*)</div>', (re.search(r'class="course-format">(.*?)</div>\s*</div>', c, re.S) or [''] * 2)[1] + '</div>')]
        info[c.split('"')[0]] = dict(format=' и '.join(x.lower() for x in tags if x in ('Онлайн', 'Офлайн')),
                                     hours=next((x.split()[0] for x in tags if 'час' in x), ''))
    return info

def parse(url):
    t = get(url); path = url[len(BASE) + 1:]; school = path.split('/')[0]
    v3 = 'class="profession-v3"' in t
    b = re.sub(r'<style.*?</style>', '', t[t.find('citybox_confirm__back'):], flags=re.S)
    course = None
    for l in re.findall(r'ld\+json[^>]*>(.*?)</script>', t, re.S):
        d = json.loads(l, strict=False)
        course = next((x for x in d.get('@graph', [d]) if x.get('@type') == 'Course'), course)
    offers = {o['name']: o for o in course['offers']}
    full, part = offers['Полная стоимость'], offers.get('Рассрочка', {})
    text = first(b, r'class="pv3-ui-head-lead">(.*?)</p>', r'class="intro__sub-title"[^>]*>(.*?)</div>') or clean(course['description'])
    if v3: pic = first(b, r'(/files/[^"\'()\s]+)_thumbs/800x640\.\w+'); ext = first(b, r'/files/[^"\'()\s]+_thumbs/800x640(\.\w+)')
    else: pic = first(b, r'gallery__item _big">\s*<img[^>]*?data-src="([^"]+)_thumbs/'); ext = first(b, r'gallery__item _big">\s*<img[^>]*?data-src="[^"]+_thumbs/[^".]+(\.\w+)')
    return dict(url=url, path=path, school=school, title=first(t, r"'course_name':'([^']*)'"), id=first(t, r"'course_id':'([^']*)'"),
                price=num(first(t, r"'price':'([^']*)'")), price_ld=num(str(full['price']).split('.')[0]),
                price_shown=num(first(b, r'class="credit-price-current">(.*?)</div>', r'class="intro-prices__current">(.*?)</div>', r'class="pv3-pv-sum">(.*?)</p>')),
                old=num(first(b, r'class="credit-price-old">(.*?)</div>', r'class="intro-prices__prev">(.*?)</div>')), month=num(str(part.get('price', '')).split('.')[0]),
                months=num(first(part.get('description', ''), r'на (\d+) месяц')),
                term=first(b, r'Твой путь: ([^<"]+)') or first(clean(b), r'(\d+ (?:недел|месяц)\w*) (?:на курс|обучения)'),
                text=text, pic=BASE + pic + ext if pic else '')

def safe_parse(url):
    for n in range(3):
        try:
            r = parse(url)
            if not (r['id'] and r['title'] and r['price']): raise ValueError('нет id, названия или цены')
            if r['price'] != r['price_ld'] or r['price_shown'] != r['price']: raise ValueError(f"цены расходятся: {r['price']}, {r['price_ld']}, {r['price_shown']}")
            return r
        except Exception as e:
            if n == 2: print(f'ПРОПУСК {url}: {e!r}')
            else: time.sleep(3)

def table(rows, path):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        return print('openpyxl не установлен, таблица пропущена')
    wb = Workbook(); ws = wb.active; ws.title = 'Фид'
    cols = [('ID', 38), ('Категория', 28), ('Название', 56), ('Цена, ₽', 11), ('Старая цена, ₽', 13), ('Скидка', 9), ('Рассрочка, ₽/мес', 14),
            ('Формат', 17), ('Ак. часы', 9), ('Срок', 12), ('Ссылка', 62), ('Картинка', 62)]
    ws.append([c for c, _ in cols])
    for i, r in enumerate(rows, 2):
        sale = r['old'] > r['price']
        ws.append([r['id'], SCHOOLS[r['school']], r['title'], r['price'], r['old'] if sale else None, round(1 - r['price'] / r['old'], 2) if sale else None,
                   r['month'] or None, r['format'], float(r['hours'].replace(',', '.')) if r['hours'] else None, r['term'], r['url'], r['pic']])
        for c in 'DEG': ws[f'{c}{i}'].number_format = '#,##0'
        ws[f'F{i}'].number_format = '0%'
        for c in 'KL': ws[f'{c}{i}'].hyperlink = ws[f'{c}{i}'].value or None; ws[f'{c}{i}'].font = Font(color='0563C1', underline='single')
    for c, (_, w) in zip(ws[1], cols):
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F3A5F'); c.alignment = Alignment(vertical='center', wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[1].height = 32; ws.freeze_panes = 'D2'; ws.auto_filter.ref = ws.dimensions
    wb.save(path)

def main():
    urls = [u for u in re.findall(r'<loc>\s*([^<\s]+)', get(BASE + '/sitemap.xml')) if u.startswith(BASE + '/') and u.count('/') == 4
            and u.split('/')[3] in SCHOOLS and u.split('/')[4] not in ('reviews', 'teachers')]
    urls = list(dict.fromkeys(urls)); info = {}
    with ThreadPoolExecutor(8) as ex:
        for d in ex.map(showcase, SCHOOLS): info.update(d)
        rows = [r for r in ex.map(safe_parse, urls) if r]
    order, seen, out = list(SCHOOLS), set(), []
    for r in sorted(rows, key=lambda r: (order.index(r['school']), not r['title'].startswith('Профессия'), r['path'])):
        if r['id'] in seen: continue   # один курс может стоять в двух школах
        seen.add(r['id']); r.update(info.get(r['url'], dict(format='', hours=''))); out.append(r)
    cats = {s: i for i, s in enumerate((s for s in SCHOOLS if any(r['school'] == s for r in out)), 1)}
    now = datetime.datetime.now().astimezone().isoformat(timespec='seconds')
    x = ['<?xml version="1.0" encoding="UTF-8"?>', f'<yml_catalog date="{now}">', '  <shop>', '    <name>МШП</name>',
         '    <company>Международная школа профессий</company>', f'    <url>{BASE}</url>', '    <currencies>',
         '      <currency id="RUB" rate="1"/>', '    </currencies>', '    <categories>']
    x += [f'      <category id="{i}">{SCHOOLS[s]}</category>' for s, i in cats.items()] + ['    </categories>', '    <offers>']
    for r in out:
        def tag(n, v): x.append(f'        <{n}>{escape(str(v))}</{n}>')
        def par(n, v, unit=''):
            if v: x.append(f'        <param name="{n}"{unit}>{escape(str(v))}</param>')
        x.append(f'      <offer id="{escape(r["id"])}" available="true">')
        tag('name', r['title']); tag('url', r['url']); tag('price', r['price'])
        if r['old'] > r['price']: tag('oldprice', r['old'])
        tag('currencyId', 'RUB'); tag('categoryId', cats[r['school']])
        if r['pic']: tag('picture', r['pic'])
        tag('vendor', 'МШП')
        facts = '. '.join(f'{k}: {v}' for k, v in (('Формат', r['format']), ('Срок обучения', r['term']), ('Академических часов', r['hours'])) if v) + '.'
        text = r['text'].rstrip('. ') + ('' if r['text'].rstrip()[-1:] in '!?' else '.')
        tag('description', f'{text} {facts}'[:2900])
        tag('shortDescription', shorten(facts, r['text'], 250))
        par('Тип', 'Профессия' if r['title'].startswith('Профессия') else 'Курс'); par('Формат обучения', r['format'])
        par('Академические часы', r['hours']); par('Срок обучения', r['term'])
        par('Платёж в рассрочку', r['month'], ' unit="₽/мес"'); par('Срок рассрочки', r['months'], ' unit="мес"')
        x.append('      </offer>')
    x += ['    </offers>', '  </shop>', '</yml_catalog>', '']
    name = os.path.join(OUT, 'feed_' + DOMAIN.replace('.', '_'))
    xml, prev = '\n'.join(x), ''
    if os.path.exists(name + '.xml'): prev = open(name + '.xml', encoding='utf8').read()
    if len(out) < max(1, 0.9 * prev.count('<offer ')):
        sys.exit(f'Собрано {len(out)} офферов, было {prev.count("<offer ")}: фид не перезаписан')
    strip = lambda s: re.sub(r'<yml_catalog date="[^"]*">', '', s)
    if strip(xml) == strip(prev): return print(f'{len(out)} офферов, изменений нет')
    open(name + '.xml', 'w', encoding='utf8').write(xml)
    table(out, name + '.xlsx')
    print(f'{len(urls)} страниц → {len(out)} офферов, {len(cats)} категорий → {name}.xml')

if __name__ == '__main__': main()
