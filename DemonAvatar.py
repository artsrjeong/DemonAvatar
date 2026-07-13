import requests
import json
import datetime
from pytz import timezone
import time
import yaml
import sqlite3
from pandas import Series, DataFrame
import os.path
import pandas as pd
import math
import openpyxl
import gspread
from dotenv import load_dotenv
import os
load_dotenv()
APP_KEY=os.getenv('APP_KEY')
APP_SECRET=os.getenv('APP_SECRET')
CANO=os.getenv('CANO')
ACNT_PRDT_CD=os.getenv('ACNT_PRDT_CD')
with open('../config.yaml', encoding='UTF-8') as f:
    _cfg = yaml.load(f, Loader=yaml.FullLoader)

ACCESS_TOKEN = ""
DISCORD_WEBHOOK_URL = _cfg['DISCORD_WEBHOOK_URL']
URL_BASE = _cfg['URL_BASE']

def send_message(msg):
    """디스코드 메세지 전송"""
    now = datetime.datetime.now()
    message = {"content": f"[{now.strftime('%Y-%m-%d %H:%M:%S')}] {str(msg)}"}
    requests.post(DISCORD_WEBHOOK_URL, data=message)
    print(message)

def get_access_token():
    """토큰 발급"""
    headers = {"content-type":"application/json"}
    body = {"grant_type":"client_credentials",
    "appkey":APP_KEY, 
    "appsecret":APP_SECRET}
    PATH = "oauth2/tokenP"
    URL = f"{URL_BASE}/{PATH}"
    res = requests.post(URL, headers=headers, data=json.dumps(body))
    ACCESS_TOKEN = res.json()["access_token"]
    return ACCESS_TOKEN
    
def hashkey(datas):
    """암호화"""
    PATH = "uapi/hashkey"
    URL = f"{URL_BASE}/{PATH}"
    headers = {
    'content-Type' : 'application/json',
    'appKey' : APP_KEY,
    'appSecret' : APP_SECRET,
    }
    res = requests.post(URL, headers=headers, data=json.dumps(datas))
    hashkey = res.json()["HASH"]
    return hashkey

def get_current_price_KOSPI(div_code="J",sym_code="122630"):
    """KOSPI 현재가 조회"""
        # 한국 주식 현재가 조회
    PATH="uapi/domestic-stock/v1/quotations/inquire-price"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
            "authorization": f"Bearer {ACCESS_TOKEN}",
            "appKey":APP_KEY,
            "appSecret":APP_SECRET,
            "tr_id":"FHKST01010100 "}
    params = {
        "FID_COND_MRKT_DIV_CODE":div_code,
        "FID_INPUT_ISCD":sym_code
    }
    res = requests.get(URL, headers=headers, params=params)
    return float(res.json()['output']['stck_prpr'])

def get_current_price(market="NAS", code="AAPL"):
    """현재가 조회"""
    PATH = "uapi/overseas-price/v1/quotations/price"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
            "authorization": f"Bearer {ACCESS_TOKEN}",
            "appKey":APP_KEY,
            "appSecret":APP_SECRET,
            "tr_id":"HHDFS00000300"}
    params = {
        "AUTH": "",
        "EXCD":market,
        "SYMB":code,
    }
    res = requests.get(URL, headers=headers, params=params)
    return float(res.json()['output']['last'])

def get_target_price(market="NAS", code="AAPL"):
    """변동성 돌파 전략으로 매수 목표가 조회"""
    PATH = "uapi/overseas-price/v1/quotations/dailyprice"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
        "authorization": f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"HHDFS76240000"}
    params = {
        "AUTH":"",
        "EXCD":market,
        "SYMB":code,
        "GUBN":"0",
        "BYMD":"",
        "MODP":"0"
    }
    res = requests.get(URL, headers=headers, params=params)
    stck_oprc = float(res.json()['output2'][0]['open']) #오늘 시가
    stck_hgpr = float(res.json()['output2'][1]['high']) #전일 고가
    stck_lwpr = float(res.json()['output2'][1]['low']) #전일 저가
    target_price = stck_oprc + (stck_hgpr - stck_lwpr) * 0.5
    return target_price

def get_stock_sum_KOSPI(code):
    """주식 잔고조회"""
    PATH = "uapi/domestic-stock/v1/trading/inquire-balance"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"VTTC8434R",
        "custtype":"P",
    }
    params = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "AFHR_FLPR_YN": "N",
        "OFL_YN": "",
        "INQR_DVSN": "02",
        "UNPR_DVSN": "01",
        "FUND_STTL_ICLD_YN": "N",
        "FNCG_AMT_AUTO_RDPT_YN": "N",
        "PRCS_DVSN": "01",
        "CTX_AREA_FK100": "",
        "CTX_AREA_NK100": ""
    }
    res = requests.get(URL, headers=headers, params=params)
    stock_list = res.json()['output1']
    evaluation = res.json()['output2']
    stock_dict = {}
    send_message(f"====주식 보유잔고====")
    for stock in stock_list:
        if int(stock['hldg_qty']) > 0 and stock['pdno']==code:
            return int(stock['hldg_qty'])
    return 0


def get_stock_balance_KOSPI():
    """주식 잔고조회"""
    PATH = "uapi/domestic-stock/v1/trading/inquire-balance"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"VTTC8434R",
        "custtype":"P",
    }
    params = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "AFHR_FLPR_YN": "N",
        "OFL_YN": "",
        "INQR_DVSN": "02",
        "UNPR_DVSN": "01",
        "FUND_STTL_ICLD_YN": "N",
        "FNCG_AMT_AUTO_RDPT_YN": "N",
        "PRCS_DVSN": "01",
        "CTX_AREA_FK100": "",
        "CTX_AREA_NK100": ""
    }
    res = requests.get(URL, headers=headers, params=params)
    stock_list = res.json()['output1']
    evaluation = res.json()['output2']
    stock_dict = {}
    send_message(f"====주식 보유잔고====")
    for stock in stock_list:
        if int(stock['hldg_qty']) > 0:
            stock_dict[stock['pdno']] = stock['hldg_qty']
            send_message(f"{stock['prdt_name']}({stock['pdno']}): {stock['hldg_qty']}주")
            time.sleep(0.1)
    send_message(f"주식 평가 금액: {evaluation[0]['scts_evlu_amt']}원")
    time.sleep(0.1)
    send_message(f"평가 손익 합계: {evaluation[0]['evlu_pfls_smtl_amt']}원")
    time.sleep(0.1)
    send_message(f"총 평가 금액: {evaluation[0]['tot_evlu_amt']}원")
    time.sleep(0.1)
    send_message(f"=================")
    return stock_dict

def get_stock_balance():
    """주식 잔고조회"""
    PATH = "uapi/overseas-stock/v1/trading/inquire-balance"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"VTTS3012R",
    }
    params = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "OVRS_EXCG_CD": "NASD",
        "TR_CRCY_CD": "USD",
        "CTX_AREA_FK200": "",
        "CTX_AREA_NK200": ""
    }
    res = requests.get(URL, headers=headers, params=params)
    stock_list = res.json()['output1']
    evaluation = res.json()['output2']
    stock_dict = {}
    send_message("====주식 보유잔고====")
    for stock in stock_list:
        if int(stock['ovrs_cblc_qty']) > 0:
            stock_dict[stock['ovrs_pdno']] = stock['ovrs_cblc_qty']
            send_message(f"{stock['ovrs_item_name']}({stock['ovrs_pdno']}): {stock['ovrs_cblc_qty']}주")
            time.sleep(0.1)
    send_message(f"주식 평가 금액: ${evaluation['tot_evlu_pfls_amt']}")
    time.sleep(0.1)
    send_message(f"평가 손익 합계: ${evaluation['ovrs_tot_pfls']}")
    time.sleep(0.1)
    send_message("=================")
    return stock_dict

def inquire_daily_ccld(code="005930",start_date="",end_date=""):
    """국내주식 주문 체결내역"""
    PATH = "uapi/domestic-stock/v1/trading/inquire-daily-ccld"
    URL = f"{URL_BASE}/{PATH}"
    params = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "INQR_STRT_DT": start_date,
        "INQR_END_DT": end_date,
        "SLL_BUY_DVSN_CD": "00",
        "INQR_DVSN":"00",
        "PDNO":code,
        "CCLD_DVSN": "00",
        "ORD_GNO_BRNO":"",
        "ODNO":"",
        "INQR_DVSN_3":"00",
        "INQR_DVSN_1":"",
        "CTX_AREA_FK100":"",
        "CTX_AREA_NK100":""
    }
    headers = {"Content-Type": "application/json",
               "authorization": f"Bearer {ACCESS_TOKEN}",
               "appKey": APP_KEY,
               "appSecret": APP_SECRET,
               "tr_id": "VTTC0081R"}

    res = requests.get(URL, headers=headers, params=params)
    print(res.json())
    return res.json()


def inquire_ccnl(start_date,end_date):
    """주식 체결 조회"""
    PATH = "uapi/overseas-stock/v1/trading/inquire-ccnl"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type": "application/json",
               "authorization": f"Bearer {ACCESS_TOKEN}",
               "appKey": APP_KEY,
               "appSecret": APP_SECRET,
               "tr_id": "VTTS3035R"} #나중에 실전투자에서는 주야간 원장 구분에 따라 달라짐
    params = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "PDNO":"",
        "ORD_STRT_DT": start_date,
        "ORD_END_DT": end_date,
        "SLL_BUY_DVSN": "00",
        "CCLD_NCCS_DVSN": "00",
        "OVRS_EXCG_CD":"NASD",
        "SORT_SQN": "AS", # 역순, 가장 최근 채결 내용만 보기 위하여
        "ORD_DT":"",
        "ORD_GNO_BRNO":"",
        "ODNO":"",
        "CTX_AREA_NK200":"",
        "CTX_AREA_FK200":""
    }
    res = requests.get(URL, headers=headers, params=params)
    return res.json()['output']

def get_order_balance():
    """주식 잔고조회"""
    PATH = "uapi/overseas-stock/v1/trading/inquire-balance"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"VTTS3012R",
    }
    params = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "OVRS_EXCG_CD": "NASD",
        "TR_CRCY_CD": "USD",
        "CTX_AREA_FK200": "",
        "CTX_AREA_NK200": ""
    }
    res = requests.get(URL, headers=headers, params=params)
    stock_list = res.json()['output1']
    evaluation = res.json()['output2']
    stock_dict = {}
    send_message("====주식 보유잔고====")
    for stock in stock_list:
        if int(stock['ovrs_cblc_qty']) > 0:
            stock_dict[stock['ovrs_pdno']] = stock['ovrs_cblc_qty']
            send_message(f"{stock['ovrs_item_name']}({stock['ovrs_pdno']}): {stock['ovrs_cblc_qty']}주")
            time.sleep(0.1)
    send_message(f"주식 평가 금액: ${evaluation['tot_evlu_pfls_amt']}")
    time.sleep(0.1)
    send_message(f"평가 손익 합계: ${evaluation['ovrs_tot_pfls']}")
    time.sleep(0.1)
    send_message("=================")
    return stock_dict

def get_balance():
    """현금 잔고조회(모의투자 사용불가)"""
    return 0
    PATH = "uapi/oversea-stock/v1/trading/inquire-psamount"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"JTTT3007R",
        "custtype":"P",
    }
    params = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "PDNO": "005930",
        "ORD_UNPR": "65500",
        "ORD_DVSN": "01",
        "CMA_EVLU_AMT_ICLD_YN": "Y",
        "OVRS_ICLD_YN": "Y"
    }
    res = requests.get(URL, headers=headers, params=params)
    cash = res.json()['output']['ord_psbl_cash']
    send_message(f"주문 가능 현금 잔고: {cash}원")
    return int(cash)

def buy_KOSPI(code="122630", qty="1", price="15000"):
    """주식 지정가 매수"""  
    PATH = "uapi/domestic-stock/v1/trading/order-cash"
    URL = f"{URL_BASE}/{PATH}"
    data = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "PDNO": code,
        "ORD_DVSN": "00",
        "ORD_QTY": str(int(qty)),
        "ORD_UNPR": price
    }
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"VTTC0802U",
        "custtype":"P",
        "hashkey" : hashkey(data)
    }
    res = requests.post(URL, headers=headers, data=json.dumps(data))
    if res.json()['rt_cd'] == '0':
        send_message(f"[매수 성공]{str(res.json())}")
        return True
    else:
        send_message(f"[매수 실패]{str(res.json())}")
        return False

def sell_KOSPI(code="122630", qty="1",price="15000"):
    """주식 시장가 매도"""
    PATH = "uapi/domestic-stock/v1/trading/order-cash"
    URL = f"{URL_BASE}/{PATH}"
    data = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "PDNO": code,
        "ORD_DVSN": "01",
        "ORD_QTY": qty,
        "ORD_UNPR": price,
    }
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"VTTC0801U",
        "custtype":"P",
        "hashkey" : hashkey(data)
    }
    res = requests.post(URL, headers=headers, data=json.dumps(data))
    if res.json()['rt_cd'] == '0':
        send_message(f"[매도 성공]{str(res.json())}")
        return True
    else:
        send_message(f"[매도 실패]{str(res.json())}")
        return False


def buy(market="NASD", code="AAPL", qty="1", price=0):
    """미국 주식 지정가 매수"""
    PATH = "uapi/overseas-stock/v1/trading/order"
    URL = f"{URL_BASE}/{PATH}"
    data = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "OVRS_EXCG_CD": market,
        "PDNO": code,
        "ORD_DVSN": "00",
        "ORD_QTY": str(int(qty)),
        "OVRS_ORD_UNPR": format(price,'.2f'),
        "ORD_SVR_DVSN_CD": "0"
    }
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"VTTT1002U",
        "custtype":"P",
        "hashkey" : hashkey(data)
    }
    res = requests.post(URL, headers=headers, data=json.dumps(data))
    if res.json()['rt_cd'] == '0':
        send_message(f"[매수 성공]{str(res.json())}")
        return True
    else:
        send_message(f"[매수 실패]{str(res.json())}")
        return False

def sell(market="NASD", code="AAPL", qty="1", price=0):
    """미국 주식 지정가 매도"""
    PATH = "uapi/overseas-stock/v1/trading/order"
    URL = f"{URL_BASE}/{PATH}"
    data = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "OVRS_EXCG_CD": market,
        "PDNO": code,
        "ORD_DVSN": "00",
        "ORD_QTY": str(int(qty)),
        "OVRS_ORD_UNPR": format(price,'.2f'),
        "ORD_SVR_DVSN_CD": "0"
    }
    headers = {"Content-Type":"application/json", 
        "authorization":f"Bearer {ACCESS_TOKEN}",
        "appKey":APP_KEY,
        "appSecret":APP_SECRET,
        "tr_id":"VTTT1001U",
        "custtype":"P",
        "hashkey" : hashkey(data)
    }
    res = requests.post(URL, headers=headers, data=json.dumps(data))
    if res.json()['rt_cd'] == '0':
        send_message(f"[매도 성공]{str(res.json())}")
        return True
    else:
        send_message(f"[매도 실패]{str(res.json())}")
        return False

def get_exchange_rate():
    """환율 조회 API 바뀌었음"""
    return 0
    PATH = "uapi/overseas-stock/v1/trading/inquire-present-balance"
    URL = f"{URL_BASE}/{PATH}"
    headers = {"Content-Type":"application/json", 
            "authorization": f"Bearer {ACCESS_TOKEN}",
            "appKey":APP_KEY,
            "appSecret":APP_SECRET,
            "tr_id":"CTRP6504R"}
    params = {
        "CANO": CANO,
        "ACNT_PRDT_CD": ACNT_PRDT_CD,
        "OVRS_EXCG_CD": "NASD",
        "WCRC_FRCR_DVSN_CD": "01",
        "NATN_CD": "840",
        "TR_MKET_CD": "01",
        "INQR_DVSN_CD": "00"
    }
    res = requests.get(URL, headers=headers, params=params)
    exchange_rate = 1270.0
    if len(res.json()['output2']) > 0:
        exchange_rate = float(res.json()['output2'][0]['frst_bltn_exrt'])
    return exchange_rate

def 수정(price):
    floor1=math.floor((price+5)/10)
    floor2=math.floor(price/10)
    if floor1==floor2:
        new_price=floor2*10+5
    else:
        new_price=floor1*10
    return new_price
    

def LogToGoogleSpreadSheet(sheetName, sheetTab, logData):
    """구글 스프레드시트 마지막 행에 로그를 추가"""
    gc = gspread.service_account(filename='../service_account.json')
    try:
        doc = gc.open(sheetName)
    except gspread.exceptions.SpreadsheetNotFound:
        doc = gc.create(sheetName)
    try:
        ws = doc.worksheet(sheetTab)
    except gspread.exceptions.WorksheetNotFound:
        ws = doc.add_worksheet(title=sheetTab, rows=100, cols=10)
    ws.append_row([logData])

# 자동매매 시작
try:
    LogToGoogleSpreadSheet("DemonAvatar", "Log", "자동매매 시작")
    # 1. retrieve last time to get ACCESS_TOKEN from config.yaml
    # 2. if 10 hours elapsed since last ACCESS_TOKEN retrieval time, get new ACCESS_TOKEN
    #    else reuse previous ACCESS_TOKEN
    # 3. get current price of KODEX leverage
    # 4. check current order status
    # 5. if there is no order, then place order for buy and sell
    # 6. check order stats every 10 minute
    # 7. if order 
    # 8. repeat order 
    KOSPI_LEV_CODE="123320"
    TIGER_DIV_CODE="0104N0"
    with open('../history.yaml', encoding='UTF-8') as f:
        _history = yaml.load(f, Loader=yaml.FullLoader)
    t_now_korea = datetime.datetime.now() # 한국 기준 현재 시간
    prev_time=_history["ACCESS_TOKEN_TIME"]
    ACCESS_TOKEN=_history["ACCESS_TOKEN"]
    prev_APP_KEY=_history["APP_KEY"]
    hour_diff=10
    if(len(prev_time)>0):
        diff=t_now_korea-datetime.datetime.strptime(prev_time,"%Y-%m-%d %H:%M:%S")
        hour_diff=(diff.days*24*60*60+diff.seconds)/3600
    # ACCESS_TOKEN 받고 10시간이 지났거나 계좌 신규 개설 등으로 APP_KEY 가 바뀌었을 경우
    if(hour_diff>=10 or APP_KEY!=prev_APP_KEY):
        ACCESS_TOKEN = get_access_token()
        _history["ACCESS_TOKEN"]=ACCESS_TOKEN
        _history["ACCESS_TOKEN_TIME"]=str(t_now_korea)[:19]
        _history["APP_KEY"]=APP_KEY        
        with open('history.yaml', 'w') as f:
            yaml.dump(_history,f)
        prev_time=str(t_now_korea)[:19]

    cur_price=get_current_price_KOSPI("J",TIGER_DIV_CODE)
    stock_dict_KOSPI=get_stock_balance_KOSPI() # 보유 주식 조회
    inquire_daily_ccld(TIGER_DIV_CODE,str(t_now_korea.year)+str(t_now_korea.month).zfill(2)+str(t_now_korea.day).zfill(2),str(t_now_korea.year)+str(t_now_korea.month).zfill(2)+str(t_now_korea.day).zfill(2))
    buy_KOSPI(TIGER_DIV_CODE,str(10),str(25000))
    while True:
        inquire_daily_ccld(TIGER_DIV_CODE,str(t_now_korea.year)+str(t_now_korea.month).zfill(2)+str(t_now_korea.day).zfill(2),str(t_now_korea.year)+str(t_now_korea.month).zfill(2)+str(t_now_korea.day).zfill(2))
        time.sleep(10)


    data=pd.read_excel('../DemonAvatar.xlsx')
    stock_count=0
    for i in range(len(data)):
        if data.iloc[i]['매수']=='Y':
            stock_count+=data.iloc[i]['주식수']
    if stock_count!=int(stock_dict_KOSPI[KOSPI_LEV_CODE]):
        send_message(f"Excel 의 보유 수량[{stock_count}]과 증권사 보유 수량[{stock_dict_KOSPI[KOSPI_LEV_CODE]}]이 다릅니다.")
        #exit()
    print(data)
    기존최저매수가=0
    i_min=0
    for i in range(len(data)):
        if data.iloc[i]['매수']=='Y':
            기존최저매수가=data.iloc[i]['주가']
            if i>0:
                매도가=data.iloc[i-1]['주가']
                if 매도가%10>=5:
                    매도가=int(매도가/10)
                    매도가=매도가*10+10
                else:
                    매도가=int(매도가/10)
                    매도가=매도가*10+5
                매도수량=data.iloc[i-1]['주식수']
            if i+1<=len(data)-1:
                매수가=data.iloc[i+1]['주가']
                if 매수가%10<5:
                    매수가=int(매수가/10)
                    매수가=매수가*10
                else:
                    매수가=int(매수가/10)
                    매수가=매수가*10+5
                매수수량=data.iloc[i+1]['주식수']
    
    sum=get_stock_sum_KOSPI(KOSPI_LEV_CODE)
    inquire_daily_ccld(KOSPI_LEV_CODE,str(t_now_korea.year)+str(t_now_korea.month).zfill(2)+str(t_now_korea.day).zfill(2),str(t_now_korea.year)+str(t_now_korea.month).zfill(2)+str(t_now_korea.day).zfill(2))
    buy_KOSPI(KOSPI_LEV_CODE,str(int(매수수량)),str(매수가))
    sell_KOSPI(KOSPI_LEV_CODE,str(int(매도수량)),str(매도가))
    
    # con=sqlite3.connect('./stock.db')
    # cur=con.cursor()
    # cur.execute("CREATE TABLE Spec(Name text,Value text)")
    # cur.execute("INSERT INTO Spec Values('Derick', '010-1234-5678');")
    # ACCESS_TOKEN = get_access_token()
    total_cash = get_balance() # 보유 현금 조회
    exchange_rate = get_exchange_rate() # 환율 조회
    stock_dict = get_stock_balance() # 보유 주식 조회

    # t_now = datetime.datetime.now(timezone('America/New_York')) # 뉴욕 기준 현재 시간
    # t_test = t_now.replace(year=2023,month=3,day=24)
    # start_date=str(t_test.year).zfill(4)+str(t_test.month).zfill(2)+str(t_test.day).zfill(2)
    # end_date=str(t_test.year).zfill(4)+str(t_test.month).zfill(2)+str(t_test.day).zfill(2)
    # trade_result=inquire_ccnl(start_date,end_date)
    # if trade_result[0]['sll_buy_dvsn_cd_name']=='매수' and format(float(trade_result[0]['ft_ord_unpr3']),'.2f')=='30.00' and trade_result[0]['ft_ord_qty']=='1':
    #     print('ok')
    


    send_message("===해외 주식 자동매매 프로그램을 시작합니다===")
    hour=0
    while True:
        t_now = datetime.datetime.now(timezone('America/New_York')) # 뉴욕 기준 현재 시간
        t_now_korea=datetime.datetime.now() # 한국 현재 시간
        diff=t_now_korea-datetime.datetime.strptime(prev_time,"%Y-%m-%d %H:%M:%S")
        hour_diff=diff.seconds/3600
        if(hour_diff>=10):
            ACCESS_TOKEN = get_access_token()
            _history["ACCESS_TOKEN"]=ACCESS_TOKEN
            _history["ACCESS_TOKEN_TIME"]=str(t_now_korea)[:19]
            _history["APP_KEY"]=APP_KEY        
            with open('history.yaml', 'w') as f:
                yaml.dump(_history,f)
            prev_time=str(t_now_korea)[:19]
        if t_now.hour!=hour:
            try:
                cur_price=get_current_price_KOSPI("J",KOSPI_LEV_CODE)
                기존최저매수가=0
                i_min=0
                for i in range(len(data)):
                    if data.iloc[i]['매수']=='Y':
                        기존최저매수가=data.iloc[i]['주가']
                        if i>0:
                            매도가=data.iloc[i-1]['주가']
                            매도수량=data.iloc[i-1]['주식수']
                        i_min=i
                
                for i in range(i_min,len(data)):
                    if data.iloc[i]['주가']>cur_price:
                        매수가=data.iloc[i]['주가']
                        매수수량=data.iloc[i]['주식수']
                매수가수정=수정(매수가)
                매도가수정=수정(매도가)
                sum=get_stock_sum_KOSPI(KOSPI_LEV_CODE)
                inquire_daily_ccld(KOSPI_LEV_CODE,str(t_now_korea.year)+str(t_now_korea.month).zfill(2)+str(t_now_korea.day).zfill(2),str(t_now_korea.year)+str(t_now_korea.month).zfill(2)+str(t_now_korea.day).zfill(2))
                buy_KOSPI(KOSPI_LEV_CODE,str(int(매수수량)),str(매수가수정))
                sell_KOSPI(KOSPI_LEV_CODE,str(int(매도수량)),str(매도가수정))

                # hour=t_now.hour
                # stock_dict = get_stock_balance()
                # time.sleep(10)
                # buy("NASD","TQQQ","1",30)
                # sell("NASD","TQQQ","1",20)
            except Exception as e:
                send_message(f"buy error:{e}")
        t_9 = t_now.replace(hour=9, minute=30, second=0, microsecond=0)
        t_start = t_now.replace(hour=9, minute=35, second=0, microsecond=0)
        t_sell = t_now.replace(hour=15, minute=45, second=0, microsecond=0)
        t_exit = t_now.replace(hour=15, minute=50, second=0,microsecond=0)
        today = t_now.weekday()
        time.sleep(10)
        
except Exception as e:
    send_message(f"[오류 발생]{e}")
    time.sleep(1)