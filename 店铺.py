import requests
import json
import time
import xlsxwriter
import pandas as pd
import requests
from lxml import etree
import pandas as pd
import random
import string


def get_module():
    url_list = []
    subject_list = []
    moq_list = []
    fobPriceWithoutUnit_list = []
    imageUrl_list = []
    curPage = 1
    while True:
        time.sleep(2)
        url = "https://kikicj.en.alibaba.com/pc_ajax/module.json?companyId=284361625&moduleId=8919138061&pageId=5118393018&path=products.htm&subPage=all&rtsProductsNumber=6773&ctzProductsNumber=6780&filter=all&SearchText=&sortType=modified-desc&scene=all&isGallery=Y&groupId=-1&curPage="+ str(curPage)
        payload = {}
        headers = {
          'authority': 'kikicj.en.alibaba.com',
          'accept': '*/*',
          'accept-language': 'zh-CN,zh;q=0.9,en;q=0.8',
          'bx-v': '2.5.14',
          'cookie': 'ali_apache_id=11.248.223.40.1716623084284.648907.2; cookie2=170c571034c57cee3c9e0e5056d96500; t=5796ee1f1a51f7504cfa6992162ff403; _tb_token_=7b3bb311387e3; cna=7ITYHh/y6UYCAQ6ROE98usbM; xman_us_f=x_l=0; acs_usuc_t=acs_rt=897fec0e33924021b5a7ab4a21ab4a9c; _samesite_flag_=true; xman_t=y0fazSfipx5RZbJ/P3Ok+wJhh5Mc24EuIyGOVPWx2DjliuY6fjpAL7wvkunpfijUG9B25RKmS5daiW7BAQJYuWKli4Cy+2+c; buyer_ship_to_info=local_country=CN; _ga=GA1.1.1252482894.1721030136; _ym_uid=1721030137500832704; _ym_d=1721030137; xman_f=wK0EClHQfMyJG/bMDZC8pUO7WnPVyqIF9FjmyEJohq8WN/nMYC01Z6/3Y934gSaFu6+67eYkq4glg1O0jSAwrYOrdvSrBpiP/+uI364RhA5qU1QG3G2mGA==; icbu_s_tag=9_11; c_csrf=40a1f583-28bb-46e5-9afd-c10fa84c4d9e; __wpkreporterwid_=710f94be-875e-4bbc-ac00-d6c331569f61; xlly_s=1; _fbp=fb.1.1722846068285.320560075229890657; _csrf_token=1723012787699; _m_h5_tk=56dcdb5274bd6531a0394a82c08de123_1723088454673; _m_h5_tk_enc=0c1b30af1affd94609dec9c1cc300bdc; _ym_isad=2; ali_apache_track=; ali_apache_tracktmp=; _ga_RVSKK1KF5N=GS1.1.1723079900.16.1.1723080549.60.0.0; cto_bundle=kW8SBF9pM2NKJTJCJTJGQyUyRm01R3BFNmZZYXhZM0ZtbUtyaFVsaHFjVHFNOHdJdWlCVkdZRHFYWnMlMkJ1cU11MzJVJTJGUXJQYkFkQkVHU0twZGI2WCUyRnBkckdlUE8wVmF1cG9yRmZFZmMlMkJVOU5JblpvQnolMkIlMkZmU3lqcFdWUlRSZ05aT0ZqbUNERUZ6UkN0YjBKRnZVUFFqQ3pNNVBnUUxDZmclM0QlM0Q; sc_g_cfg_f=sc_b_currency=USD&sc_b_locale=zh_CN&sc_b_site=CN; _uetsid=b63a82f052d711ef97998b683d7b1c7c; _uetvid=9e7ed3c0427f11efb56adb1625422ef9; NWG=SNW; JSESSIONID=8CAF686A3864EF2733E885676331A8AD; ug_se_c=organic_1723080556698; tfstk=ffkxH9XSKUY0kARihmOuI4dvAltokxnqwqoCIP4c143-lqemmEliwO38rnyiiCyT6V4onrm0hcNsP21mnP0MBPiUrVXimVjqa2mCnxA4IOe4QRTH-pv3mmyaCEyot3j4FlZTfdV_1a_RqjcH-pvncTvfQILHbygcQPZ_CoNbczt8xo6bCS6_P3E_jZ11hViW2lz7cZNblg17YkU15fKvWzsbSOhsSF88tCjFBOH8VFzIDsBUcYrvEPo0yetje9PYRmaRCebBi3zTzvTkw0uxGqqrWpL8dXu-BWw9HwrxNDe7oJOdw-nouvejpEB0q84uOuMBj6zoer0sH7thp52SKWwjZQ80s-EK5xuAXOgIqDD4aALdPPl0Y8ZtQH1TW5szZvDKFX73JlfX23CN_SZlpc1CZZo3fnE8-npO_1Py4uUH23CN_SZz2yxvk15aa35..; isg=BNLSghO14Nkn0hzAWnezI6VZI5i049Z98LGjq5woCgVNr3CphHYGjTuJHwuT304V; ug_se_c=organic_1723080732837; JSESSIONID=193DCE2725D0A4818C4D9BDC527B7DF0',
          'referer': 'https://kikicj.en.alibaba.com/productlist.html?spm=a2700.shop_index.88.15.2fd8187efu7xKA',
          'sec-ch-ua': '"Chromium";v="104", " Not A;Brand";v="99", "Google Chrome";v="104"',
          'sec-ch-ua-mobile': '?0',
          'sec-ch-ua-platform': '"Windows"',
          'sec-fetch-dest': 'empty',
          'sec-fetch-mode': 'cors',
          'sec-fetch-site': 'same-origin',
          'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/104.0.0.0 Safari/537.36'
        }
        response = requests.request("GET", url, headers=headers, data=payload)
        curPage = curPage + 1
        productList = json.loads(response.text)['moduleData']['data']['productList']
        if len(productList) == 0:
            break

        for product in productList:
            uuurl = product['url']
            subject = product['subject']
            moq = product['moq']
            fobPriceWithoutUnit = product['fobPriceWithoutUnit']
            imageUrl = product['imageUrls']['x350']

            url_list.append('https:'+uuurl)
            subject_list.append(subject)
            moq_list.append(moq)
            fobPriceWithoutUnit_list.append(fobPriceWithoutUnit)
            imageUrl_list.append('https:'+imageUrl)

            print(str(curPage) + ' ' + subject)

    df = pd.DataFrame({'url': url_list, 'subject': subject_list, 'moq': moq_list,
                       'fobPriceWithoutUnit': fobPriceWithoutUnit_list, 'imageUrl': imageUrl_list})

    df.to_excel('数据.xlsx', engine='xlsxwriter', index=False, encoding='utf-8')


def get_container():
    df = pd.read_excel('数据.xlsx')
    url_list = list(df['url'])
    res_df_list = []
    for llll, url in enumerate(url_list):
        time.sleep(1)
        # url = "https://www.alibaba.com/product-detail/Sy63-2914300XKZ16A-chinese-supplier-HAVAL-H6_1601162210306.html"
        payload = {}
        headers = {
            'authority': 'www.alibaba.com',
            'accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.9',
            'accept-language': 'zh-CN,zh;q=0.9,en;q=0.8',
            'cache-control': 'max-age=0',
            'cookie': 'ali_apache_id=11.248.223.40.1716623084284.648907.2; cookie2=170c571034c57cee3c9e0e5056d96500; t=5796ee1f1a51f7504cfa6992162ff403; _tb_token_=7b3bb311387e3; cna=7ITYHh/y6UYCAQ6ROE98usbM; xman_us_f=x_l=0; acs_usuc_t=acs_rt=897fec0e33924021b5a7ab4a21ab4a9c; _samesite_flag_=true; xman_t=y0fazSfipx5RZbJ/P3Ok+wJhh5Mc24EuIyGOVPWx2DjliuY6fjpAL7wvkunpfijUG9B25RKmS5daiW7BAQJYuWKli4Cy+2+c; buyer_ship_to_info=local_country=CN; _ga=GA1.1.1252482894.1721030136; _ym_uid=1721030137500832704; _ym_d=1721030137; xman_f=wK0EClHQfMyJG/bMDZC8pUO7WnPVyqIF9FjmyEJohq8WN/nMYC01Z6/3Y934gSaFu6+67eYkq4glg1O0jSAwrYOrdvSrBpiP/+uI364RhA5qU1QG3G2mGA==; icbu_s_tag=9_11; c_csrf=40a1f583-28bb-46e5-9afd-c10fa84c4d9e; __wpkreporterwid_=710f94be-875e-4bbc-ac00-d6c331569f61; xlly_s=1; _fbp=fb.1.1722846068285.320560075229890657; _csrf_token=1723012787699; _m_h5_tk=56dcdb5274bd6531a0394a82c08de123_1723088454673; _m_h5_tk_enc=0c1b30af1affd94609dec9c1cc300bdc; _ym_isad=2; ali_apache_track=; ali_apache_tracktmp=; _ga_RVSKK1KF5N=GS1.1.1723079900.16.1.1723080549.60.0.0; cto_bundle=kW8SBF9pM2NKJTJCJTJGQyUyRm01R3BFNmZZYXhZM0ZtbUtyaFVsaHFjVHFNOHdJdWlCVkdZRHFYWnMlMkJ1cU11MzJVJTJGUXJQYkFkQkVHU0twZGI2WCUyRnBkckdlUE8wVmF1cG9yRmZFZmMlMkJVOU5JblpvQnolMkIlMkZmU3lqcFdWUlRSZ05aT0ZqbUNERUZ6UkN0YjBKRnZVUFFqQ3pNNVBnUUxDZmclM0QlM0Q; sc_g_cfg_f=sc_b_currency=USD&sc_b_locale=zh_CN&sc_b_site=CN; _uetsid=b63a82f052d711ef97998b683d7b1c7c; _uetvid=9e7ed3c0427f11efb56adb1625422ef9; NWG=SNW; JSESSIONID=8CAF686A3864EF2733E885676331A8AD; ug_se_c=organic_1723080556698; tfstk=ffkxH9XSKUY0kARihmOuI4dvAltokxnqwqoCIP4c143-lqemmEliwO38rnyiiCyT6V4onrm0hcNsP21mnP0MBPiUrVXimVjqa2mCnxA4IOe4QRTH-pv3mmyaCEyot3j4FlZTfdV_1a_RqjcH-pvncTvfQILHbygcQPZ_CoNbczt8xo6bCS6_P3E_jZ11hViW2lz7cZNblg17YkU15fKvWzsbSOhsSF88tCjFBOH8VFzIDsBUcYrvEPo0yetje9PYRmaRCebBi3zTzvTkw0uxGqqrWpL8dXu-BWw9HwrxNDe7oJOdw-nouvejpEB0q84uOuMBj6zoer0sH7thp52SKWwjZQ80s-EK5xuAXOgIqDD4aALdPPl0Y8ZtQH1TW5szZvDKFX73JlfX23CN_SZlpc1CZZo3fnE8-npO_1Py4uUH23CN_SZz2yxvk15aa35..; isg=BNLSghO14Nkn0hzAWnezI6VZI5i049Z98LGjq5woCgVNr3CphHYGjTuJHwuT304V; ug_se_c=organic_1723080732837; JSESSIONID=193DCE2725D0A4818C4D9BDC527B7DF0',
            'sec-ch-ua': '"Chromium";v="104", " Not A;Brand";v="99", "Google Chrome";v="104"',
            'sec-ch-ua-mobile': '?0',
            'sec-ch-ua-platform': '"Windows"',
            'sec-fetch-dest': 'document',
            'sec-fetch-mode': 'navigate',
            'sec-fetch-site': 'none',
            'sec-fetch-user': '?1',
            'upgrade-insecure-requests': '1',
            'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/104.0.0.0 Safari/537.36'
        }
        try:
            response = requests.request("GET", url, headers=headers, data=payload)
            val = (str(str(response.text).split('window.detailData = ')[1]).split('window.detailData.scVersion = "1.0.68";')[0]).replace('}}};', '}}}')
            item1 = json.loads(val)['globalData']['product']['productKeyIndustryProperties']
            item2 = json.loads(val)['globalData']['product']['productOtherProperties']
            result1 = {item['attrName']: [item['attrValue']] for item in item1}
            result2 = {item['attrName']: [item['attrValue']] for item in item2}
            result1.update(result2)
            print(str(llll) + '  ' + str(result1))
            cur_df = pd.DataFrame(result1)
            cur_df['url'] = url
            res_df_list.append(cur_df)
        except Exception as e:
            print(e)
            continue

    hb_df = pd.concat(res_df_list)
    hb_df = pd.merge(df, hb_df, on='url', how='left')
    hb_df.to_excel('结果.xlsx', index=False)


def create_string_number(n):
    """生成一串指定位数的字符+数组混合的字符串"""
    m = random.randint(1, n)
    a = "".join([str(random.randint(0, 9)) for _ in range(m)])
    b = "".join([random.choice(string.ascii_letters) for _ in range(n - m)])
    return ''.join(random.sample(list(b + a), n))


def xiazhaitp():
    albbb_df = pd.read_excel('结果.xlsx')
    img_name = []

    img_list = list(albbb_df['imageUrl'])
    for k, url in enumerate(img_list):
        name = create_string_number(20)
        img_name.append(name)
        path = 'img\\' + str(name) + '.jpg'

        payload = {}
        headers = {
            'authority': 'cbu01.alicdn.com',
            'accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.9',
            'accept-language': 'zh-CN,zh;q=0.9,en;q=0.8',
            'cache-control': 'no-cache',
            'pragma': 'no-cache',
            'sec-ch-ua': '"Chromium";v="104", " Not A;Brand";v="99", "Google Chrome";v="104"',
            'sec-ch-ua-mobile': '?0',
            'sec-ch-ua-platform': '"Windows"',
            'sec-fetch-dest': 'document',
            'sec-fetch-mode': 'navigate',
            'sec-fetch-site': 'none',
            'sec-fetch-user': '?1',
            'upgrade-insecure-requests': '1',
            'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/104.0.0.0 Safari/537.36'
        }

        try:
            r = requests.request("GET", str(url), data=payload)
        except Exception as e:
            try:
                r = requests.request("GET", str(url), data=payload)
            except Exception as e:
                r = requests.request("GET", str(url), data=payload)

        with open(path, 'wb') as f:
            f.write(r.content)
        print(path + ' 保存图片完毕')

    ffff = pd.DataFrame({'img_name': img_name})
    ffff.to_excel('img.xlsx')


if __name__ == '__main__':
    get_module()
    get_container()
    xiazhaitp()