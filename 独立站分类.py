import re
import pandas as pd
import os

def get_keyword(name):
    keywords_text = open(name, 'r+', encoding='utf-8')
    keywords = keywords_text.readlines()
    keywords = [i.replace('\n', '') for i in keywords]
    return keywords

keywords_ = get_keyword('关键词.txt')

path = input(r'请输入独立站所需分类数据的所在路径，如(C:\Users\admin\Downloads\页面划分2.xlsx):')
df = pd.read_excel(path)
fenlei_path = input(r'请输入分类数据需要保存到的路径和文件名，如(C:\Users\admin\Downloads\总的分类数据.xlsx):')
df['分类'] = ''

for index, row in df.iterrows():
    url = row['页数']
    yuming = row['域名']
    # print(url)
    url_list_2 = url.split('/')
    urls_list = url_list_2[-1].split('-')
    pattern = r'^sb\d+$'
    sb_str = [s for s in url_list_2 if re.match(pattern, s)]
    if 'how' in urls_list or 'when' in urls_list or 'who' in urls_list or 'where' in urls_list or 'why' in urls_list or 'what' in urls_list:
        df.at[index, '分类'] = '非目标'
    elif url == yuming:
        df.at[index, '分类'] = '非目标'
    elif url_list_2[-1] == 'results' or url_list_2[-1] == 'result':
        df.at[index, '分类'] = '非目标'
    elif str(url).startswith('de.') or str(url).startswith('fr.') or str(url).startswith('ir.') or str(url).startswith('ga.') \
            or str(url).endswith('/null') or str(url).endswith('/shop-the-looks') or str(url).endswith('/make-it-you') \
            or str(url).endswith('/no-results') or str(url).endswith('/favorites') or str(url).endswith('/authorize') \
            or str(url).endswith('/collection') or str(url).endswith('/undefined') or str(url).endswith('/callback')\
            or str(url).endswith('/sale') or str(url).endswith('/contact'):
        df.at[index, '分类'] = '非目标'
    elif yuming != 'apt2b.com' and '/pages/' in url:
        df.at[index, '分类'] = '非目标'
    elif yuming != 'dwr.com' and yuming != 'hay.com' and 'order' in url:
        df.at[index, '分类'] = '非目标'
    elif str(url).startswith('link') or str(url).startswith('ukstore.') or str(url).startswith('frgaming.') or str(url).startswith('ukgaming.')\
        or str(url).startswith('eustore.') or str(url).startswith('eugaming.') or str(url).startswith('segaming.') \
            or str(url).startswith('frstore.') or str(url).startswith('destore.') or str(url).startswith('degaming.')\
            or str(url).startswith('esgaming.') or str(url).startswith('/aboutus') or str(url).startswith('/message')\
            or str(url).endswith('/shop') or str(url).endswith('/blog') or str(url).endswith('/browse') or str(url).endswith('/required')\
            or str(url).endswith('/trade') or str(url).startswith('schedule.') or str(url).endswith('/business') or str(url).endswith('/authenticated')\
            or str(url).endswith('/challenge') or str(url).endswith('results') or str(url).endswith('report') or str(url).startswith('business.')\
            or str(url).startswith('archarge.') or str(url).endswith('upload') or str(url).endswith('commission') or str(url).endswith('info')\
            or str(url).endswith('/search') or str(url).endswith('/stores') or str(url).endswith('sale') or str(url).endswith('sales')\
            or str(url).endswith('ready-to-ship') or str(url).startswith('community.') or str(url).endswith('.pdf') or str(url).endswith('.jpg')\
            or str(url).endswith('.png') or str(url).endswith('/best-sellers') or str(url).endswith('/s') or str(url).endswith('jax')\
            or str(url).endswith('.woff2') or str(url).endswith('.ttf') or str(url).startswith('investors.') or str(url).endswith('comfort')\
            or str(url).endswith('explore-all') or str(url).startswith('support.') or str(url).endswith('-plan') or str(url).startswith('roomplanner.')\
            or str(url).endswith('/show') or str(url).startswith('secure.') or str(url).endswith('/recently_viewed') or str(url).endswith('services') \
            or str(url).endswith('contact_us') or str(url).endswith('/lists') or str(url).endswith('/catalog') or str(url).endswith('package') \
            or str(url).endswith('/replace') or str(url).endswith('card') or str(url).endswith('/decor') or str(url).endswith('sale') or str(url).endswith('view')\
            or str(url).endswith('.php'):
        df.at[index, '分类'] = '非目标'
    elif len(sb_str) != 0:
        df.at[index, '分类'] = '目录页'
    elif yuming != 'hermanmiller.com' and '/product/' in url:
        df.at[index, '分类'] = '产品页'
    elif yuming != 'hermanmiller.com' and '/products/' in url:
        df.at[index, '分类'] = '产品页'
    else:
        for keyword in keywords_:
            keyword_0 = keyword.split('分')[0]
            keyword_1 = keyword.split('分')[1]
            keyword_2 = keyword.split('分')[2]
            if keyword_0 == '全部':
                if keyword_1 in url and '/result-' not in url:
                    df.at[index, '分类'] = keyword_2

df.to_excel('output.xlsx', index=False)

df = pd.read_excel('output.xlsx')
empty_rows = df[df['分类'].isna()]

empty_rows.to_excel('output2.xlsx', index=False)

df = df.dropna(subset=['分类'])
df.to_excel('output.xlsx', index=False)

df2 = pd.read_excel('output2.xlsx')
df2['分类'] = ''
for index, row in df2.iterrows():
    url = row['页数']
    yuming = row['域名']
    url_list_2 = url.split('/')
    urls_list = url_list_2[-1].split('-')
    if '1stopbedrooms.com' == yuming:
        print(urls_list)
        print(url_list_2)
    if yuming == '1stopbedrooms.com' and len(url_list_2) == 2 and len(urls_list) > 2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == '1stopbedrooms.com' and len(url_list_2) == 2 and len(urls_list) == 1:
        df2.at[index, '分类'] = '目录页'
    elif yuming == '1stopbedrooms.com' and len(url_list_2) == 2 and len(urls_list) == 2:
        df2.at[index, '分类'] = '目录页'
    elif yuming == '1stopbedrooms.com' and len(url_list_2) > 2:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'afw.com' and '/search' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'afw.com' and str(url).endswith('/blog'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'afw.com' and str(url).endswith('/p'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'afw.com' and '/build-sectional/' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'afw.com' and len(url_list_2) == 2 and len(urls_list) == 2:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'afw.com' and len(url_list_2) > 2 and len(urls_list) == 2:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'afw.com' and len(url_list_2) > 2 and len(urls_list) == 1:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'afw.com' and len(url_list_2) == 2 and len(urls_list) == 1:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'afw.com' and len(url_list_2) == 2 and len(urls_list) > 2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'americansignaturefurniture.com' and len(url_list_2) == 2:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'apt2b.com' and 'shop' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'apt2b.com' and 'pages' in url and 'builder' not in url:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'apt2b.com' and 'collections' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'apt2b.com':
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'article.com' and len(urls_list) <= 3:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'ashleyfurniture.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'autonomous.ai' and ('ourblog' in url or '/en-ca/' in url or 'fr-fr' in url or 'en-nl' in url or 'en-gb' in url):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'autonomous.ai' and len(url_list_2) > 2 and len(urls_list) > 1:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'autonomous.ai':
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'badcock.com' and not str(url).startswith('badcock.com'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'badcock.com' and len(url.split('/')[-1].split('-')) == 2:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'badcock.com' and len(url_list_2) == 2 and len(urls_list) == 1:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'badcock.com' and len(urls_list) > 2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'bassettfurniture.com' and (str(url).startswith('club') or str(url).startswith('stores') or str(url.split('/')[-1]).startswith('dz')):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'bassettfurniture.com' and ('collection' in url or str(url).endswith('asp') or str(url).endswith('aspx')):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'bassettfurniture.com' and '-dz' in url:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'bassettfurniture.com' and len(urls_list) <= 3:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'bassettfurniture.com' and len(urls_list) > 3:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'bludot.com' and len(url_list_2) == 2 and str(url).endswith('html'):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'bludot.com' and str(url).endswith('html'):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'burrow.com' and len(url_list_2) > 2 and len(urls_list) >= 2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'castlery.com' and str(url).endswith('/ready-ship'):
        df2.at[index, '分类'] = '非目标'
    elif (yuming == 'cb2.com' or yuming == 'crateandbarrel.com') and str(url).endswith('/1'):
        df2.at[index, '分类'] = '目录页'
    elif (yuming == 'cb2.com' or yuming == 'crateandbarrel.com') and (re.search(r'/s\d+$', url) or re.search(r'/f\d+$', url)):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'cityfurniture.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'colemanfurniture.com' and str(url).startswith('m.'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'colemanfurniture.com' and len(url_list_2) > 2:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'colemanfurniture.com' and 'filter' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'colemanfurniture.com' and len(url_list_2) == 2 and len(urls_list) > 2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'dutchcrafters.com' and not str(url).startswith('dutchcrafters.com'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'dutchcrafters.com' and not str(url).endswith('aspx'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'dwr.com' and str(url).endswith('html'):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'dwr.com':
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'eldoradofurniture.com' and str(url).endswith('html'):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'eldoradofurniture.com' and '/index.html' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'eldoradofurniture.com' and str(url).endswith('outlet.'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'eldoradofurniture.com' and len(urls_list) > 1 and len(url_list_2) >= 2:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'ethanallen.com' and 'shop' in url and str(url).endswith('html'):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'ethanallen.com' and 'shop' in url and not str(url).endswith('html'):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'ethanallen.com' and 'collections' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'ethanallen.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'flexispot.com' and len(urls_list) >= 4 and len(url_list_2) == 2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'flexispot.com' and 'category' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'flexispot.com' and not str(url).startswith('flexispot.com'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'flexispot.com':
        df2.at[index, '分类'] = '0'
    elif yuming == 'haworth.com' and '/na/' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'haworth.com' and str(url).startswith('store.') and 'collection' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'hay.com' and str(url).startswith('view.'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'hay.com' and str(url).endswith('new'):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'hay.com' and 'collection' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'hay.com' and '/' in url and '-' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'hay.com' and re.search(r'/\d+\.html$', url):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'hay.com' and 'us.hay.com' == url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'hermanmiller.com' and str(url).startswith('store.') and re.search(r'/\d+\.html$', url):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'hermanmiller.com' and 'products' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'hermanmiller.com' and str(url).startswith('store.') and not str(url).endswith('.html'):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'hermanmiller.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'homary.com' and (str(url).startswith('uk.') or str(url).startswith('ca.') or str(url).startswith('es.') or str(url).startswith('m.') ):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'homary.com' and 'item' in url:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'homary.com' and ('category' in url or 'lego' in url):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'homemakers.com' and re.search(r'/\d+\.html$', url):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'homemakers.com' and str(url).endswith('.html'):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'homemakers.com' and 'homemakers.com/shop' in url and len(url_list_2) >= 4:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'homemakers.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'homesquare.com' and '--c' in url and str(url).endswith('htm'):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'homesquare.com' and str(url).endswith('htm'):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'homfurniture.com' and re.search(r'/\d+$', url):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'insideweather.com' and str(url).endswith('.pdf'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'interiordefine.com' and 'living' in url and (len(url_list_2) == 4 or len(url_list_2) == 3):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'interiordefine.com' and 'dining' in url and (len(url_list_2) == 4 or len(url_list_2) == 3):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'interiordefine.com' and 'bedroom' in url and len(url_list_2) == 3:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'interiordefine.com' and 'living' in url and len(url_list_2) > 4:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'interiordefine.com' and 'dining' in url and len(url_list_2) > 4:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'interiordefine.com' and 'bedroom' in url and len(url_list_2) > 3:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'jeromes.com' and 'jeromes.com/furniture' in url and len(url_list_2) <= 3:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'jeromes.com' and 'jeromes.com/furniture' in url and len(url_list_2) > 3:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'jeromes.com' and 'collection' in url:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'jeromes.com' and len(url_list_2) == 2 and len(urls_list) >=2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'jeromes.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'joybird.com' and len(url_list_2) == 2:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'joybird.com' and len(url_list_2) > 2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'la-z-boy.com' and '/mp/' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'la-z-boy.com' and '/mb/' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'la-z-boy.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'livingspaces.com' and 'store' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'livingspaces.com' and 'departments' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'livingspaces.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'madisonliquidators.com' and '/job/' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'madisonliquidators.com' and 'item' in url:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'madisonliquidators.com' and 'item' not in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'mathishome.com' and'mathishome.com/mathis-home/' in url and str(url).endswith('.html'):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'mathishome.com' and 'mathishome.com/mathis-home/' in url and not str(url).endswith('.html'):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'mathishome.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'mybobs.com' and ('search' in url or 'collection' in url) and str(url).startswith('mybobs.com'):
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'mybobs.com' and 'store' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'mybobs.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'perigold.com' and 'daily-sales' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'perigold.com' and len(url_list_2) == 2 and len(urls_list)>1:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'perigold.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'polywood.com' and 'polywood.com/' in url and '.html' in url and len(url_list_2) == 2:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'roveconcepts.com' and len(url_list_2) == 2 and len(urls_list)> 1:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'roveconcepts.com' and 'user' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'roveconcepts.com' and re.search(r'/\d+$', url):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'sierralivingconcepts.com' and str(url).endswith('aspx'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'slumberland.com' and len(url_list_2) == 2 and len(urls_list)> 1:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'slumberland.com' and '.html' in url:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'slumberland.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'roomstogo.com' and len(url_list_2) == 2 and len(urls_list) > 1:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'steinhafels.com' and 'store' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'steinhafels.com' and 'search' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'steinhafels.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'thedump.com' and re.search(r'-p\d+$', url):
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'thedump.com' and len(urls_list) > 3:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'thedump.com':
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'theroomplace.com' and not str(url).startswith('theroomplace.com'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'thewoodveneerhub.com' and not str(url).startswith('thewoodveneerhub.com'):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'thewoodveneerhub.com' and 'collection' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'valuecityfurniture.com' and '/search/' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'valuecityfurniture.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'valyoufurniture.com' and 'collections' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'valyoufurniture.com':
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'zinus.com' and ('order' in url or '@' in url):
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'zinus.com' and 'collection' in url:
        df2.at[index, '分类'] = '目录页'
    elif yuming == 'zinus.com' and '/' in url and '-' in url:
        df2.at[index, '分类'] = '产品页'
    elif yuming == 'zurifurniture.com' and '/index/page/' in url:
        df2.at[index, '分类'] = '非目标'
    elif yuming == 'zurifurniture.com' and len(url_list_2) >=3 and len(urls_list)>=2:
        df2.at[index, '分类'] = '产品页'
    try:
        if yuming == 'roomandboard.com' and len(str(url).split('catalog')[1].split('/')) <= 3:
            df2.at[index, '分类'] = '目录页'
        elif yuming == 'roomandboard.com' and len(str(url).split('catalog')[1].split('/')) > 3:
            df2.at[index, '分类'] = '产品页'
    except:
        pass
    else:
        for keyword in keywords_:
            keyword_0 = keyword.split('分')[0]
            keyword_1 = keyword.split('分')[1]
            keyword_2 = keyword.split('分')[2]
            if keyword_0 == yuming:
                if keyword_1 in url:
                    df2.at[index, '分类'] = keyword_2
df2.to_excel('output2.xlsx', index=False)

df2 = pd.read_excel('output2.xlsx')
empty_rows = df2[df2['分类'].isna()]

empty_rows.to_excel('output3.xlsx', index=False)

df2 = df2.dropna(subset=['分类'])
df2.to_excel('output2.xlsx', index=False)

df3 = pd.read_excel('output3.xlsx')
df3['分类'] = ''
for index, row in df3.iterrows():
    url = row['页数']
    yuming = row['域名']
    url_list_2 = url.split('/')
    urls_list = url_list_2[-1].split('-')
    if yuming == 'birchlane.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'bludot.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'burrow.com':
        df3.at[index, '分类'] = '目录页'
    elif yuming == 'cb2.com' and (str(url).startswith('jobs.') or '.aspx' in url):
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'cb2.com':
        df3.at[index, '分类'] = '目录页'
    elif yuming == 'homfurniture.com' and str(url).endswith('-guide'):
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'homfurniture.com' and str(url).endswith('/customize-me'):
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'homfurniture.com' and '/buying-guides/' in url:
        df3.at[index, '分类'] = '非目标'
    elif (yuming == 'castlery.com' or yuming == 'interiordefine.com' or yuming == 'crateandbarrel.com' or yuming == 'polywood.com' or yuming == 'homfurniture.com' or yuming == 'cb2.com' or yuming == 'roveconcepts.com' or yuming == 'eldoradofurniture.com') and len(urls_list) > 3:
        df3.at[index, '分类'] = '产品页'
    elif (yuming == 'castlery.com' or yuming == 'interiordefine.com' or yuming == 'crateandbarrel.com' or yuming == 'polywood.com' or yuming == 'homfurniture.com' or yuming == 'cb2.com' or yuming == 'roveconcepts.com' or yuming == 'eldoradofurniture.com') and len(urls_list) <= 3:
        df3.at[index, '分类'] = '目录页'
    elif yuming == 'haworth.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'roveconcepts.com' and '/ar/' in url:
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'roomandboard.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'zurifurniture.com' and '_' in url:
        df3.at[index, '分类'] = '产品页'
    elif yuming == 'zurifurniture.com':
        df3.at[index, '分类'] = '目录页'
    elif yuming == 'furniturerow.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'roomstogo.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'colemanfurniture.com' and '/search' in url:
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'colemanfurniture.com':
        df3.at[index, '分类'] = '目录页'
    elif yuming == 'homary.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'hay.com' and ('referral.' in url or 'dvus.' in url):
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'hay.com':
        df3.at[index, '分类'] = '目录页'
    elif yuming == 'homethreads.com' and '.webp' in url:
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'homethreads.com':
        df3.at[index, '分类'] = '目录页'
    elif yuming == 'sierralivingconcepts.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming == 'thewoodveneerhub.com':
        df3.at[index, '分类'] = '非目标'
    elif yuming != 'upliftdesk.com' and yuming != 'rh.com' and yuming !='steelcase.com':
        df3.at[index, '分类'] = '非目标'
    else:
        pass
df3.to_excel('output3.xlsx', index=False)

merged_df = pd.concat([df, df2, df3])
merged_df.to_excel(fenlei_path, index=False)
file_paths = ['output.xlsx', 'output2.xlsx', 'output3.xlsx']
for file_path in file_paths:
    try:
        os.remove(file_path)
    except:
        pass
