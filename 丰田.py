import requests
from lxml import etree
import pandas as pd
import random
import string


# url = "http://www.137pei.com/Product/Goods?orderby=&qcode=&bcode=144&ccode=&tcode=&fcode=&type=&page=1&rows=4535&site=15"
# url = "http://www.137pei.com/Product/Goods?orderby=&qcode=&bcode=100000000007&ccode=&tcode=&fcode=&type=&page=2&rows=5000&site=7"
# url = 'http://www.137pei.com/Product/Goods?orderby=&qcode=&bcode=100000000008&ccode=&tcode=&fcode=&type=&page=4&rows=5000&site=8'
# url = 'http://www.137pei.com/Product/Goods?orderby=&qcode=&bcode=100000000017&ccode=&tcode=&fcode=&type=&page=3&rows=5000&site=17'
# url = 'http://www.137pei.com/Product/Goods?orderby=&qcode=&bcode=100000000016&ccode=&tcode=&fcode=&type=&page=2&rows=5000&site=16'
# url = 'http://www.137pei.com/Product/Goods?orderby=&qcode=&bcode=100000000023&ccode=&tcode=&fcode=&type=&page=2&rows=5000&site=23'
# url = 'http://www.137pei.com/Product/Goods?orderby=&qcode=&bcode=100000000019&ccode=&tcode=&fcode=&type=&page=1&rows=5000&site=19'
# payload = {}
# headers = {
#   'Accept': 'application/json, text/javascript, */*; q=0.01',
#   'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
#   'Connection': 'keep-alive',
#   'Cookie': 'web_status=e57b7e048d3b4df9939d01779bb6a523; headzt=15; Hm_lvt_20ee5d4d5d361628f250172f32bc9622=1718247025; listzt=0; uwebsite=4E2BC6FDAED10BCAD9480061E8F9ED873862FC4D9DFA511E565CC6B1DF490E8E3634528BAE3B6B7BCC943647F1BF1982917A2F0EEA2AF1AB7ECE810659BA3F6755C828E1FA76FB0842AC09078ADC5E9CA7EDEB01D0CCBCEB1145253B1C91015E6ED72092D67B9E852D2DC819EA704E5C6A155B39410E6963B58FDAB32F1B8D634543491D50FBA69EEAC7334A26A53A87; Hm_lpvt_20ee5d4d5d361628f250172f32bc9622=1718350191',
#   'Referer': 'http://www.137pei.com/product/list?bcode=144',
#   'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/104.0.0.0 Safari/537.36',
#   'X-Requested-With': 'XMLHttpRequest'
# }
#
# response = requests.request("GET", url, headers=headers, data=payload)
#
# re_js = json.loads(response.text)
# pd.DataFrame(re_js['rows']).to_excel("ys1.xlsx", index=False)


def create_string_number(n):
    """生成一串指定位数的字符+数组混合的字符串"""
    m = random.randint(1, n)
    a = "".join([str(random.randint(0, 9)) for _ in range(m)])
    b = "".join([random.choice(string.ascii_letters) for _ in range(n - m)])
    return ''.join(random.sample(list(b + a), n))


def xiazhaitp():
    albbb_df = pd.read_excel('一山企业 - 丰田.xlsx', sheet_name='丰田')
    img_name = []

    img_list = list(albbb_df['Img'])
    for k, url in enumerate(img_list):
        # url = '/Upload/15/images/产品图片/2022-1-18-19/9P2-6M090-AA 预热塞 N351N350 (2).jpg'
        name = create_string_number(20)
        img_name.append(name)
        path = 'fengtian\\' + str(name) + '.jpg'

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
            r = requests.request("GET", 'http://www.137pei.com'+ str(url), headers=headers, data=payload)
        except Exception as e:
            try:
                r = requests.request("GET", 'http://img.137pei.com' + str(url), headers=headers, data=payload)
            except Exception as e:
                r = requests.request("GET", 'http://img.137pei.com/' + str(url), headers=headers, data=payload)

        with open(path, 'wb') as f:
            f.write(r.content)
        print(path + ' 保存图片完毕')

    ffff = pd.DataFrame({'img_name': img_name})
    ffff.to_excel('fengtian111.xlsx')


if __name__ == '__main__':
    xiazhaitp()
