from pathlib import Path
from PIL import Image, ImageOps, ImageEnhance
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

ROOT=Path(r'D:\opencode\family_art_direction'); AS=ROOT/'assets'; PRE=ROOT/'final_prepared'; PRE.mkdir(exist_ok=True)
OUT=ROOT/'Evolution_Family_Alekseeva_FINAL.pptx'
prs=Presentation(); prs.slide_width=Inches(13.333333); prs.slide_height=Inches(7.5); blank=prs.slide_layouts[6]
C={'bg':'172522','bg2':'101916','paper':'F0E9DC','paper2':'E4DCCC','ink':'202A26','light':'F4EEE3','muted':'AAB2AA','mutedLight':'66736B','ochre':'C39B60','terra':'B9664F','sage':'829482','line':'4B5C53','lightLine':'B7B2A6'}
def rgb(k):return RGBColor.from_string(C[k])
def font(r,sz,col='ink',bold=False,name='Segoe UI'):
 r.font.name=name;r.font.size=Pt(sz);r.font.bold=bold;r.font.color.rgb=rgb(col)
 rpr=r.font._element
 for tag in ('a:latin','a:ea','a:cs'):
  n=rpr.find(tag,rpr.nsmap)
  if n is None:n=parse_xml(f'<{tag} {nsdecls("a")} typeface="{name}"/>');rpr.append(n)
  else:n.set('typeface',name)
def rect(s,x,y,w,h,fill='paper',alpha=0,name=None):
 z=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h));z.fill.solid();z.fill.fore_color.rgb=rgb(fill);z.line.fill.background();z.name=name or 'Подложка'
 if alpha:
  sf=z.fill._xPr.solidFill;sr=sf.find('{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr')
  if sr is not None:sr.append(parse_xml(f'<a:alpha {nsdecls("a")} val="{int((100-alpha)*1000)}"/>'))
 return z
def text(s,content,x,y,w,h,sz=18,col='ink',bold=False,f='Segoe UI',align=PP_ALIGN.LEFT,spacing=1.08,name='Текст'):
 z=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h));z.name=name;tf=z.text_frame;tf.clear();tf.word_wrap=True;tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
 for i,v in enumerate(str(content).split('\n')):
  p=tf.paragraphs[0] if i==0 else tf.add_paragraph();p.alignment=align;p.space_before=p.space_after=Pt(0);p.line_spacing=spacing;r=p.add_run();r.text=v;font(r,sz,col,bold,f)
 return z
def line(s,x1,y1,x2,y2,col='line',width=1.1,name='Линия'):
 z=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Inches(x1),Inches(y1),Inches(x2),Inches(y2));z.line.color.rgb=rgb(col);z.line.width=Pt(width);z.name=name;return z
def pic(s,file,x,y,w,h,name=None,focus=.5):
 file=AS/file;out=PRE/f'{file.stem}_{int(w*100)}x{int(h*100)}_{int(focus*100)}.jpg'
 if not out.exists():
  with Image.open(file) as im:
   im=im.convert('RGB')
   if file.stem in ('01_prokudin_generations','13_family_portrait_1913') and im.width/im.height>1.4:im=im.crop((int(im.width*.105),0,int(im.width*.895),im.height))
   if file.stem in ('03_soviet_dacha','04_soviet_family_1967','08_moscow_three_generations'):
    im=im.crop((int(im.width*.145),0,int(im.width*.855),im.height))
   im=ImageOps.fit(im,(int(w*200),int(h*200)),Image.Resampling.LANCZOS,centering=(.5,focus));im.save(out,quality=96)
 z=s.shapes.add_picture(str(out),Inches(x),Inches(y),Inches(w),Inches(h));z.name=name or f'Фото_{file.stem}';return z
def footer(s,n,dark=False,credit=''):
 text(s,credit,.66,7.17,11,.18,8.5,'muted' if dark else 'mutedLight',name='Источник')
 text(s,f'{n:02d}',12.13,7.14,.5,.18,9,'ochre' if dark else 'terra',True,align=PP_ALIGN.RIGHT,name='Номер слайда')
def slide(section,title,sub='',n=0,dark=False):
 s=prs.slides.add_slide(blank);s.background.fill.solid();s.background.fill.fore_color.rgb=rgb('bg' if dark else 'paper')
 text(s,section.upper(),.67,.48,6.8,.25,10,'ochre' if dark else 'terra',True,name='Рубрика')
 text(s,title,.65,.94,11.9,.77,34 if len(title)<43 else 30,'light' if dark else 'ink',True,'PT Serif',spacing=.98,name='Заголовок')
 if sub:text(s,sub,.67,1.93 if len(title)>=43 else 1.8,11.65,.39,14,'muted' if dark else 'mutedLight',name='Подзаголовок')
 if n:footer(s,n,dark)
 return s
def num(s,n,x,y,dark=False):text(s,f'{n:02d}',x,y,.43,.23,10,'ochre' if dark else 'terra',True,name='Маркер')
def listrow(s,n,head,body,x,y,w,dark=False):
 num(s,n,x,y,dark);text(s,head,x+.56,y,w-.56,.34,16,'light' if dark else 'ink',True,name='Пункт');text(s,body,x+.56,y+.43,w-.56,.62,13,'muted' if dark else 'mutedLight',name='Пояснение')

# 01
s=prs.slides.add_slide(blank);s.background.fill.solid();s.background.fill.fore_color.rgb=rgb('bg')
pic(s,'01_prokudin_generations.jpg',7.52,0,5.82,7.5,focus=.42);rect(s,7.52,0,5.82,7.5,'bg',78,'Затемнение_фото')
text(s,'ИССЛЕДОВАТЕЛЬСКИЙ ПРОЕКТ',.72,.7,5.75,.25,10,'ochre',True,name='Рубрика');text(s,'Эволюция\nсемьи',.68,1.32,6.45,1.85,48,'light',True,'PT Serif',spacing=.96,name='Заголовок');text(s,'в современном обществе',.73,3.45,5.65,.42,21,'ochre',True,'PT Serif',name='Подзаголовок');text(s,'Исследование семейных ценностей\nи структуры',.73,4.23,4.82,.67,16,'muted',name='Описание');text(s,'Алексеева Анастасия Андреевна · 9 «Д»',.73,5.47,5.82,.28,13,'light',True,name='Автор');text(s,'Руководитель: Черепанова Наталья Сергеевна\nМБОУ СОШ № 47, г. Киров · 2026',.73,5.91,5.93,.53,10.5,'muted',name='Руководитель');text(s,'ПАМЯТЬ. ВЫБОР. БЛИЗОСТЬ.',.73,6.85,4.4,.22,9,'ochre',True,name='Девиз');footer(s,1,True,'Фото: С. М. Прокудин-Горский · около 1910 г. · Library of Congress · Public domain')
# 02 personal question
s=slide('Введение','Семья остаётся важной — но меняется','Почему хочется разобраться не в спорах, а в реальных изменениях',2,True)
text(s,'Не просто спорить\nо «правильной» семье,\nа увидеть картину целиком',.73,2.72,6.38,1.59,28,'light',True,'PT Serif',spacing=1.06,name='Главный тезис')
text(s,'Личный интерес — понять, откуда у родителей\nи старших родственников другие представления\nо семье и родительстве.',.75,4.7,5.87,1.0,15,'muted',name='Личный контекст')
for i,(h,b) in enumerate([('Личный опыт','разные взгляды у поколений'),('Общество','споры о браке и родительстве'),('Демография','изменения структуры семьи')]):listrow(s,i+1,h,b,7.49,2.74+i*1.11,4.73,True)
# 03 goals
s=slide('Паспорт проекта','Цель и три задачи','Исследовательский, социальный проект · 20.09.2026–16.12.2026',3)
text(s,'ЦЕЛЬ',.73,2.69,1.1,.23,10,'terra',True);text(s,'Выявить изменения\nв структуре семьи\nи семейных ценностях',.7,3.22,5.37,1.45,27,'ink',True,'PT Serif',spacing=1.03);text(s,'и понять причины этих перемен',.73,5.07,5.15,.35,14,'mutedLight')
for i,(h,b) in enumerate([('Раскрыть понятие','Определение семьи, её функции и основные типы'),('Сравнить ценности','Представления молодёжи и старшего поколения'),('Оценить перспективы','Возможные последствия изменений в будущем')]):listrow(s,i+1,h,b,7.05,2.68+i*1.14,5.1)
text(s,'ПРОДУКТ',7.05,6.29,1.03,.2,9,'terra',True);text(s,'презентация + информационный буклет',8.08,6.29,3.75,.24,11,'mutedLight')
# 04 family functions
s=slide('Понятие семьи','Семья — это система связей','Родство или супружество, общий быт, забота и социальная ответственность',4)
text(s,'Не набор ролей,\nа ежедневная работа\nотношений',.72,2.68,3.36,1.25,24,'terra',True,'PT Serif')
for i,(h,b) in enumerate([('Репродуктивная','рождение детей'),('Воспитательная','социализация и развитие'),('Хозяйственная','быт и общие ресурсы'),('Эмоциональная','поддержка и принятие')]):listrow(s,i+1,h,b,4.46,2.65+i*.89,3.12)
pic(s,'14_family_meal.jpg',8.18,2.63,4.43,3.97,focus=.45);text(s,'Совместная повседневность — то, что объединяет все функции',8.2,6.73,4.35,.2,8.5,'mutedLight',name='Подпись')
# 05 types
s=slide('Исторический контекст','Четыре системы брачных отношений','В разные эпохи и в разных регионах эти формы могли существовать одновременно',5)
for i,(h,b,note) in enumerate([('Групповой брак','Несколько мужчин и женщин','первобытное общество'),('Полигиния','Один мужчина и несколько женщин','например, у части скотоводов'),('Полиандрия','Одна женщина и несколько мужчин','редкая историческая форма'),('Моногамия','Один мужчина и одна женщина','преобладающая форма брака')]):
 y=2.6+i*.93;text(s,h,.77,y,3.35,.32,18,'ink',True,'PT Serif');text(s,b,4.26,y+.02,4.56,.36,14,'mutedLight');text(s,note,9.18,y+.03,3.1,.34,12,'terra')
text(s,'Это типологические формы, а не оценка «правильности» семьи',.77,6.51,7.2,.28,11,'mutedLight')
# 06 history
s=slide('История семьи в России','Одна семья — разные эпохи','Меняется не только состав семьи, но и пространство, в котором она живёт',6)
pic(s,'13_family_portrait_1913.jpg',.67,2.65,4.02,3.45,focus=.45);pic(s,'04_soviet_family_1967.jpg',4.91,2.65,3.28,3.45,focus=.42);pic(s,'03_soviet_dacha.jpg',8.41,2.65,4.25,3.45,focus=.42)
for x,year,head,body,w in [(.67,'1913','Формальная семья','Студийный портрет, иерархия\nи представление семьи обществу',3.94),(4.91,'1967','Городская семья','Работа, город, мобильность\nи новая повседневность',3.15),(8.41,'1981','Своя территория','Дом, дача и семейный досуг\nв позднесоветской жизни',4.13)]:
 text(s,year,x,6.22,w,.32,17,'terra',True,'PT Serif',name=f'Год_{year}');text(s,head,x+1.0 if year!='1913' else x+1.15,6.25,w-1.0,.24,12,'ink',True,name='Эпоха');text(s,body,x,6.65,w,.45,10,'mutedLight',name='Комментарий')
footer(s,6,False,'Фото: Boasson and Eggler · Александр Невежин / РИА Новости · В. Лозовский / РИА Новости')
# 07 full timeline
s=slide('Эволюция семьи в России','От патриархата к разнообразию моделей','Изменения не были линейными: социальные группы и поколения менялись в разном темпе',7)
line(s,.86,3.33,12.34,3.33,'lightLine',1.8)
for i,(year,head,body) in enumerate([('До XVIII','Патриархат','род · община · иерархия'),('XVIII–XIX','Личный выбор','города · европеизация'),('XIX–XX','Малая семья','урбанизация · новые роли'),('1917–30-е','Перелом','эмансипация · детские сады'),('40–80-е','Партнёрство','равенство · 1–2 ребёнка'),('1990–сейчас','Разнообразие','гибкие роли · разные модели')]):
 x=.85+i*1.93;text(s,year,x,2.66,1.73,.28,12,'terra',True);line(s,x,3.33,x+1.57,3.33,'terra',1.8);text(s,head,x,3.74,1.69,.46,13.5,'ink',True);text(s,body,x,4.49,1.64,.78,12.5,'mutedLight')
text(s,'Современная семья сочетает личный выбор\nс продолжающейся поддержкой традиционных ценностей',.86,5.8,10.1,.76,20,'ink',True,'PT Serif')
# 08 lifecycle
s=slide('Современная семья','Жизненный цикл — шесть этапов','Это смена задач и ролей, а не оценка «правильности» семьи',8)
for i,(h,b) in enumerate([('Свободный выбор','добрачный период'),('Пара','образование диады'),('Маленькие дети','новые родительские роли'),('Подростки','диалог и самостоятельность'),('Отделение детей','«пустое гнездо»'),('Поздний возраст','новый семейный этап')]):
 x=.74+(i%3)*4.14;y=2.75+(i//3)*1.7;text(s,f'0{i+1}',x,y,.5,.3,14,'terra',True);text(s,h,x+.61,y,3.06,.38,16,'ink',True);text(s,b,x+.61,y+.48,3.07,.42,13,'mutedLight')
# 09 trends
s=slide('Демографические изменения','Меняются сценарии, а не потребность в семье','Качественные тенденции исследования — без выдуманных процентов и опросов',9,True)
text(s,'ПОЗЖЕ',.72,2.69,3.9,.64,35,'ochre',True,'PT Serif');text(s,'брак и родительство',.75,3.55,4.44,.34,16,'light',True);text(s,'Образование, работа и финансовая\nсамостоятельность часто идут первыми',.75,4.18,4.44,.65,13,'muted')
for i,(h,b) in enumerate([('Разнообразнее союзы','незарегистрированные отношения и повторные браки'),('Меняется структура','снижение рождаемости, неполные семьи и рост доли многодетных'),('Выше значение выбора','карьера, самореализация и гибкие семейные роли')]):listrow(s,i+1,h,b,6.09,2.7+i*1.13,6.01,True)
# 10 youth values
s=slide('Ценности молодёжи','Традиционное и новое не исключают друг друга','Семья остаётся значимой, но меняется иерархия жизненных приоритетов',10)
for x,h,b,col in [(.76,'СЕМЬЯ','близость и поддержка','terra'),(4.71,'РАЗВИТИЕ','образование и карьера','sage'),(8.66,'СВОБОДА','самореализация и выбор','ochre')]:
 text(s,h,x,2.87,3.45,.46,25,col,True,'PT Serif');text(s,b,x,3.57,3.39,.45,14,'mutedLight')
text(s,'Не «новое вместо семьи»,\nа семья в новой системе координат',.77,4.96,9.49,.84,24,'ink',True,'PT Serif')
# 11 generations
s=prs.slides.add_slide(blank);s.background.fill.solid();s.background.fill.fore_color.rgb=rgb('bg')
pic(s,'12_grandmother_love.jpg',0,0,7.06,7.5,focus=.48)
text(s,'МЕЖПОКОЛЕНЧЕСКИЕ ОТНОШЕНИЯ',7.52,.67,5.18,.42,9.5,'ochre',True,name='Рубрика');text(s,'Близость\n— это диалог',7.47,1.38,5.25,1.33,38,'light',True,'PT Serif',spacing=.98,name='Заголовок');text(s,'Не «старшие учат, младшие слушаются»,\nа обмен опытом в обе стороны.',7.52,3.0,4.92,.73,17,'muted',name='Тезис')
for i,(head,body) in enumerate([('Старшие','жизненный опыт, память, традиции'),('Молодые','технологии, новые идеи, другой взгляд')]):listrow(s,i+1,head,body,7.52,4.37+i*.92,4.6,True)
text(s,'Уважение остаётся.\nМеняется способ говорить друг с другом.',7.52,6.35,4.85,.56,14,'ochre',True,'PT Serif',name='Вывод');footer(s,11,True,'Фото: Jim McKinney · CC BY-SA 4.0 · Wikimedia Commons')
# 12 experience
s=slide('Передача опыта','Опыт движется в обе стороны','Традиции не исчезают — они встраиваются в новый способ общения',12)
pic(s,'06_beadwork_generations.jpg',.67,2.63,5.7,3.88,focus=.47)
for i,(h,b) in enumerate([('Память и практика','Старшие передают жизненный и профессиональный опыт'),('Цифровая помощь','Подростки помогают с сервисами, гаджетами и соцсетями'),('Дистанция без разрыва','Мессенджеры и видеозвонки поддерживают связь')]):listrow(s,i+1,h,b,6.89,2.71+i*1.13,5.28)
text(s,'Фото: NARA 285652 · около 1936 г. · Public domain',.68,6.69,5.62,.18,8,'mutedLight',name='Источник фото')
# 13 values
s=slide('Семейные ценности','Ценности видны в поступках','Забота в ежедневной жизни',13,True)
for sh in list(s.shapes):
 if sh.name in ('Рубрика','Заголовок','Подзаголовок'): sh.width=Inches(5.35)
pic(s,'05_fidelity_care.jpg',6.4,0,6.94,7.5,focus=.47);rect(s,6.4,0,6.94,7.5,'bg',70,'Затемнение_фото')
text(s,'Любовь\nи уважение',.73,2.61,4.75,.85,28,'light',True,'PT Serif');text(s,'доверие и эмоциональная опора',.75,3.68,4.87,.35,14,'muted')
for i,(h,b) in enumerate([('Забота','помощь близким в трудностях'),('Развитие','образование и новые возможности'),('Диалог','открытое общение и решение конфликтов'),('Традиции','память и преемственность')]):
 y=4.43+i*.51;text(s,h,.75,y,1.39,.26,12,'ochre',True);text(s,b,2.24,y,3.5,.3,11,'muted')
footer(s,13,True,'Фото: Mericaktar · FIDELITY · CC BY-SA 4.0')
# 14 tech
s=slide('Медиа и технологии','Связь стала проще — близость не автоматической','Технологии усиливают и поддержку, и отчуждение',14)
text(s,'СБЛИЖАЕТ',.76,2.69,2.6,.26,11,'terra',True)
for i,v in enumerate(['видеозвонки родственникам','совместное обучение и досуг','планирование быта','ответственное родительство']):text(s,'—',.78,3.26+i*.56,.22,.22,11,'terra');text(s,v,1.14,3.25+i*.56,3.39,.38,14,'ink')
text(s,'ОТДАЛЯЕТ',5.24,2.69,2.61,.26,11,'mutedLight',True)
for i,v in enumerate(['замещение живого общения','кибербуллинг и утечка данных','зависимость от соцсетей','искажённый кризисный образ семьи']):text(s,'—',5.26,3.26+i*.56,.22,.22,11,'mutedLight');text(s,v,5.61,3.25+i*.56,3.07,.38,14,'ink')
pic(s,'10_tablet_elder.jpg',9.07,2.63,3.53,3.9,focus=.48);text(s,'Фото: Sigismund von Dobschütz · CC BY-SA 3.0',9.08,6.69,3.51,.18,8,'mutedLight')
# 15 factors
s=slide('Факторы трансформации','На семейные решения влияет контекст','Экономика, культура, ценности и право действуют вместе',15)
text(s,'«Когда создавать семью?»',.75,2.71,4.8,.45,24,'ink',True,'PT Serif')
for i,(h,b) in enumerate([('Экономика','доход · работа · жильё\nобразование · защита'),('Культура','традиции · религия\nмиграция · глобализация'),('Ценности','свобода · равенство\nсамореализация'),('Право','брак · пособия · ипотека\nзащита прав')]):
 x=.77+(i%2)*2.6;y=3.59+(i//2)*1.25;text(s,h,x,y,2.25,.34,16,'terra',True);text(s,b,x,y+.43,2.26,.62,13,'mutedLight')
pic(s,'17_city_couple.jpg',6.27,2.63,6.33,3.97,focus=.49);text(s,'Фото: Billie Grace Ward · CC BY 2.0',6.29,6.72,6.3,.18,8,'mutedLight')
# 16 policy
s=slide('Государственная семейная политика','Поддержка — не готовое решение','Результат зависит от сочетания мер и жизненной ситуации семьи',16)
for i,(h,b) in enumerate([('Финансовая поддержка','Пособия, материнский капитал и льготная ипотека'),('Работа и семья','Отпуска по уходу, гибкий график и развитие яслей'),('Защита прав','Гарантии детей и социальное сопровождение в кризисе')]):listrow(s,i+1,h,b,.77,2.71+i*1.13,5.72)
rect(s,7.12,2.64,5.48,3.73,'bg',name='Тёмный_акцент');text(s,'Жильё · доход · занятость\nдоступность услуг · социальный стресс',7.55,3.12,4.61,.87,20,'ochre',True,'PT Serif',align=PP_ALIGN.CENTER);text(s,'Меры работают не отдельно,\nа как система условий',7.68,4.65,4.31,.72,16,'light',True,align=PP_ALIGN.CENTER)
# 17 conclusion
s=slide('Результаты исследования','Главная ценность — качество отношений','Семья меняет форму, но не теряет потребности в близости',17,True)
text(s,'Будущее семьи\nзависит от ценностей,\nкоторые мы выбираем сами',.73,2.72,6.23,1.49,28,'light',True,'PT Serif',spacing=1.04);text(s,'Взаимопонимание · уважение · поддержка',.75,4.69,5.99,.3,14,'ochre',True)
text(s,'В ходе работы изучены история семьи,\nтрансформация ценностей и влияние\nвнешних факторов.',.75,5.29,5.9,.82,13,'muted')
text(s,'ЧТО ИССЛЕДОВАТЬ ДАЛЬШЕ',7.35,2.72,4.95,.26,10,'ochre',True)
for i,v in enumerate(['Семья и цифровое поколение','Трудности молодой семьи','Поддержка неполных семей']):listrow(s,i+1,v,'',7.36,3.35+i*.85,4.79,True)
# 18 final
s=prs.slides.add_slide(blank);s.background.fill.solid();s.background.fill.fore_color.rgb=rgb('bg')
pic(s,'08_moscow_three_generations.jpg',7.2,0,6.14,7.5,focus=.43);rect(s,7.2,0,6.14,7.5,'bg',72,'Затемнение_фото')
text(s,'Семья —\nэто продолжение\nдруг друга',.73,1.28,6.18,1.84,38,'light',True,'PT Serif',spacing=1.0)
text(s,'Не обязательно в форме.\nОбязательно в заботе.',.75,3.63,5.44,.7,19,'ochre',True,'PT Serif')
text(s,'Спасибо за внимание',.75,5.24,5.7,.48,24,'light',True,'PT Serif');text(s,'Алексеева Анастасия Андреевна · 2026',.75,6.11,5.0,.28,11,'muted')
footer(s,18,True,'Фото: Retired electrician · Москва · CC0 · Wikimedia Commons')
# 19 sources
s=slide('Приложение','Источники и материалы','Полные адреса сохранены в списке литературы исходного проекта',19)
sources=['Знание.Россия — «Семейные ценности»','Томская областная универсальная научная библиотека','B17 — материал о семейных отношениях','Российское общество социологов','КиберЛенинка — государственная семейная политика','Гарант — правовые материалы','Центр демографического анализа — «Год семьи»']
for i,v in enumerate(sources):text(s,f'{i+1:02d}',.78,2.59+i*.44,.4,.22,10,'terra',True);text(s,v,1.4,2.59+i*.44,10.61,.3,11.5,'ink')
text(s,'ФОТОГРАФИИ · WIKIMEDIA COMMONS',.78,5.98,4.41,.22,9,'terra',True)
text(s,'Прокудин-Горский · Boasson and Eggler · Александр Невежин / РИА Новости · В. Лозовский / РИА Новости\nJim McKinney · Mericaktar · NARA · Sigismund von Dobschütz · Rhoda Baer · Billie Grace Ward · Retired electrician\nПодробные ссылки, авторы и лицензии — в отдельном файле «Источники_фотографий.md»',.78,6.31,11.61,.61,9,'mutedLight')
prs.core_properties.title='Эволюция семьи в современном обществе';prs.core_properties.subject='Исследование семейных ценностей и структуры';prs.core_properties.author='Алексеева Анастасия Андреевна';prs.core_properties.comments='Редактируемая презентация. Фотографии, фон, подложки, текст и графика размещены отдельными объектами.';prs.save(OUT);print(OUT);print(len(prs.slides))
