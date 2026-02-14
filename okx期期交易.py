import ccxt
import pandas as pd
import time
import os
import sys
from datetime import datetime

# ==========================================
# 🔑 [安全模組] 排除金鑰衝突與導航
# ==========================================
try:
    base_dir = os.path.dirname(os.path.abspath(__file__))
    sys.path.insert(0, base_dir)
    import my_keys as keys 
except ImportError:
    print("❌ 錯誤：找不到 my_keys.py！")
    sys.exit()

# ==========================================
# 📝 模組一：財報管家 (對接 V9.0 格式)
# ==========================================
class ReportManager:
    def __init__(self, folder_name="期期對沖財報"):
        base_dir = os.path.dirname(os.path.abspath(__file__))
        self.folder = os.path.join(base_dir, folder_name)
        if not os.path.exists(self.folder):
            os.makedirs(self.folder)

        self.filename = os.path.join(self.folder, f"V18_實戰財報_{datetime.now().strftime('%Y%m')}.xlsx")
        
        # 依照截圖需求優化欄位：合併 V9 簡潔性與 V18 專業數據
        self.columns = [
            "時間", "幣種", "類別", "近端(多)", "遠端(空)", 
            "年化APR", "槓桿後APR", "剩餘天數", "淨獲利(U)", 
            "本單投入(U)", "目前總資產(U)", "預計獲利日", "備註"
        ]
        self.init_excel()

    def init_excel(self):
        if not os.path.exists(self.filename):
            df = pd.DataFrame(columns=self.columns)
            df.to_excel(self.filename, index=False)

    def log(self, data, profit, lev_apr, total_bal, pos_size, remark="V18.7 複利啟動"):
        new_row = {
            "時間": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "幣種": data['symbol'], "類別": "期期對沖",
            "近端(多)": data['near_id'], "遠端(空)": data['far_id'],
            "年化APR": f"{data['raw_apr']*100:.2f}%",
            "槓桿後APR": f"{lev_apr*100:.2f}%",
            "剩餘天數": f"{data['days_left']:.1f}",
            "淨獲利(U)": f"{profit:.2f}",
            "本單投入(U)": f"{pos_size:.2f}",
            "目前總資產(U)": f"{total_bal:.2f}",
            "預計獲利日": data['expiry_date'],
            "備註": remark
        }
        try:
            df = pd.read_excel(self.filename)
            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
            df.to_excel(self.filename, index=False)
            print(f"✅ 財報更新成功！目前資產: {total_bal:.2f} U")
        except Exception as e:
            print(f"⚠️ 財報寫入失敗: {e}")

# ==========================================
# 🧠 模組二：V18.7 核心交易機器人
# ==========================================
class V18CalendarBot:
    def __init__(self):
        self.exchange = ccxt.okx({
            'apiKey': keys.API_KEY,      
            'secret': keys.SECRET_KEY,   # 這裡會讀取 my_keys.py 內的變數
            'password': keys.PASSPHRASE,
            'enableRateLimit': True,
            'options': {'defaultType': 'future'}
        })
        self.reporter = ReportManager()
        
        # [護城河] 策略儀表板
        self.params = {
            # 市值前十標的 (扣除穩定幣)
            'WATCH_LIST': ['BTC', 'ETH', 'BNB', 'SOL', 'XRP', 'ADA', 'DOGE', 'TRX', 'DOT', 'AVAX'],
            'CAPITAL_RATIO': 0.5,       # 每次動用總資金 30%
            'LEVERAGE': 3,              # 槓桿鎖定 3倍
            'ENTRY_APR': 0.1,          # 原始年化門檻 10.5%
        }
        
        # 預載市場資料，用於檢查最小下單量
        self.exchange.load_markets()
        print(f"🛡️ V18.7 機器人啟動 | 標的清單: 市值前十名")

    def countdown(self, seconds):
        """動態倒數計時器"""
        for i in range(seconds, 0, -1):
            print(f"\r⏳ 深度掃描中... 剩餘 {i} 秒再次發動 ", end="", flush=True)
            time.sleep(1)
        print("\r" + " " * 60 + "\r", end="")

    def check_min_order(self, symbol, amount):
        """[新增邏輯] 檢查是否符合交易所最小下單數"""
        market = self.exchange.market(symbol)
        min_size = market['limits']['amount']['min']
        if amount < min_size:
            print(f"⚠️ 規模不足: {symbol} 下單量 {amount:.4f} < 最小限制 {min_size}")
            return False
        return True

    def get_compounded_sizing(self):
        """計算複利倉位規模"""
        try:
            balance = self.exchange.fetch_balance()
            total_u = balance['USDT']['free']
            pos_size = total_u * self.params['CAPITAL_RATIO']
            return total_u, pos_size
        except Exception as e:
            print(f"❌ 餘額讀取失敗: {e}"); return 0, 0

    def calculate_alpha(self, symbol):
        """數據計算邏輯"""
        try:
            markets = self.exchange.fetch_markets()
            futures = [m for m in markets if m['base'] == symbol and m['quote'] == 'USDT' and m['type'] == 'future']
            sorted_f = sorted(futures, key=lambda x: x['expiry'])
            if len(sorted_f) < 2: return None
            
            near, far = sorted_f[0], sorted_f[1]
            t_n, t_f = self.exchange.fetch_ticker(near['id']), self.exchange.fetch_ticker(far['id'])
            
            spread = (t_f['last'] - t_n['last']) / t_n['last']
            if spread <= 0: return None
            
            days = (far['expiry'] - datetime.now().timestamp()*1000) / (1000 * 3600 * 24)
            raw_apr = spread * (365 / max(days, 1))
            
            return {
                "symbol": symbol, "spread": spread, "days_left": days,
                "raw_apr": raw_apr, "expiry_date": datetime.fromtimestamp(far['expiry'] / 1000).strftime('%Y-%m-%d'),
                "near_id": near['id'], "far_id": far['id'], "p_near": t_n['last']
            }
        except: return None

    def run(self):
        """主循環：掃描、校驗、下單、倒數"""
        while True:
            try:
                print(f"\n📡 市場雷達掃描中... ({datetime.now().strftime('%H:%M:%S')})")
                best_opp, max_apr = None, 0
                
                for sym in self.params['WATCH_LIST']:
                    data = self.calculate_alpha(sym)
                    if not data: continue
                    curr_apr = data['raw_apr'] * self.params['LEVERAGE']
                    print(f"   - {sym:4} | 預期總年化: {curr_apr*100:.2f}%")
                    if curr_apr > max_apr:
                        max_apr = curr_apr; best_opp = data

                target = self.params['ENTRY_APR'] * self.params['LEVERAGE']
                if best_opp and max_apr >= target:
                    total_bal, pos_size = self.get_compounded_sizing()
                    
                    # 計算張數並進行最小下單數校驗
                    qty = (pos_size * self.params['LEVERAGE']) / best_opp['p_near']
                    
                    if self.check_min_order(best_opp['near_id'], qty) and self.check_min_order(best_opp['far_id'], qty):
                        profit = pos_size * self.params['LEVERAGE'] * best_opp['spread']
                        
                        # [下單開關]
                        self.exchange.create_market_buy_order(best_opp['near_id'], qty)
                        self.exchange.create_market_sell_order(best_opp['far_id'], qty)
                        
                        self.reporter.log(best_opp, profit, max_apr, total_bal, pos_size)
                        print(f"🔥 條件達成！執行 {best_opp['symbol']}。")
                        self.countdown(3600)
                    else:
                        print("⏭️ 略過本次機會 (下單量低於交易所限制)")
                        self.countdown(60)
                else:
                    self.countdown(60)
            except KeyboardInterrupt:
                print("\n👋 程式手動停止。"); break
            except Exception as e:
                print(f"⚠️ 異常: {e}"); time.sleep(30)

if __name__ == "__main__":
    bot = V18CalendarBot()
    bot.run()