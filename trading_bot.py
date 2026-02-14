"""
================================================================================
🤖 日曆套利交易機器人 - 主程式 (trading_bot.py)
================================================================================

【項目目標】
  實現全自動化日曆套利交易，目標年化報酬 15-25%（扣除成本）
  不宜設置過高目標（>30%）因為市場不總是有那麼好的機會

【工作流程】
  1. 初始化 → 連接交易所，加載市場數據
  2. 掃描市場 → 逐一檢查監控的標的
  3. 計算機會 → 評估年化APR和風險評分
  4. 做出決策 → 符合條件立即下單
  5. 記錄操作 → 財報Excel自動更新
  6. 等待 → 等待下一個掃描週期

【核心概念】
  日曆套利的本質：
    買便宜的（近端合約） + 賣貴的（遠端合約）
    = 確定且無風險的利潤（理論上）
    
  但實際需要考慮：
    ✓ 手續費：買賣各0.02%
    ✓ 滑點：市場厚度不足導致偏離
    ✓ 資金成本：借貸利息
    ✓ 時間成本：複利機會
    
  所以真實年化通常是表面的 70%-80%

================================================================================
"""

import ccxt
import time
import logging
import sys
from datetime import datetime
from typing import Dict, Optional, Tuple

# 導入配置和工具
from config import (
    ExchangeConfig,
    StrategyConfig,
    LogConfig,
    ReportConfig,
    CostConfig,
    validate_config
)
from utils import (
    FinanceCalculator,
    RiskAssessment,
    ReportGenerator,
    TimeUtils,
    ValidationUtils
)

# ============================================================================
# 日誌配置
# ============================================================================
LogConfig.ensure_log_dir()
logging.basicConfig(
    level=logging.INFO,
    format=LogConfig.LOG_FORMAT,
    handlers=[
        logging.FileHandler(f"{LogConfig.LOG_DIR}/{LogConfig.LOG_FILE}"),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# 導入API密鑰
try:
    import my_keys as keys
except ImportError:
    logger.error("❌ 找不到 my_keys.py，請確保該文件存在且包含 API_KEY, SECRET_KEY, PASSPHRASE")
    sys.exit(1)


# ============================================================================
# 主類：日曆套利交易機器人
# ============================================================================
class CalendarSpreadBot:
    """
    日曆套利交易機器人主類
    
    職責：
      1. 連接交易所
      2. 掃描市場機會
      3. 執行交易
      4. 記錄數據
    """
    
    def __init__(self):
        """
        初始化機器人
        
        流程：
          1. 驗證配置
          2. 連接OKX交易所
          3. 構建市場快取
          4. 初始化報告生成器
        """
        # 驗證配置
        logger.info("🔍 驗證配置參數...")
        try:
            validate_config()
        except ValueError as e:
            logger.error(f"❌ 配置驗證失敗: {e}")
            sys.exit(1)
        
        # 連接交易所
        logger.info("🔌 連接OKX交易所...")
        self.exchange = self._init_exchange()
        
        # 初始化狀態
        self._market_cache = {}      # 市場數據快取
        self._cache_time = 0         # 快取時間戳
        self._loop_count = 0         # 循環計數
        self._trades_executed = 0    # 已執行交易數
        
        # 初始化報告生成器
        self.reporter = ReportGenerator()
        
        logger.info("✅ 機器人初始化完成")
        logger.info(f"   監控標的: {', '.join(StrategyConfig.WATCH_LIST)}")
        logger.info(f"   進場門檻: {StrategyConfig.ENTRY_APR_THRESHOLD*100:.1f}% 年化")
        logger.info(f"   掃描週期: 每 {StrategyConfig.SCAN_INTERVAL} 秒")
    
    def _init_exchange(self) -> ccxt.okx:
        """
        初始化交易所連接
        
        Returns:
            ccxt.okx: OKX交易所實例
        """
        try:
            exchange = ccxt.okx({
                'apiKey': keys.API_KEY,
                'secret': keys.SECRET_KEY,
                'password': keys.PASSPHRASE,
                'enableRateLimit': ExchangeConfig.ENABLE_RATE_LIMIT,
                'options': {'defaultType': ExchangeConfig.DEFAULT_TYPE}
            })
            
            # 加載市場信息
            exchange.load_markets()
            logger.info(f"✅ 交易所連接成功，已載入 {len(exchange.symbols)} 個交易對")
            
            return exchange
            
        except Exception as e:
            logger.error(f"❌ 交易所連接失敗: {e}")
            sys.exit(1)
    
    def _refresh_market_cache(self) -> None:
        """
        刷新市場數據快取
        
        邏輯：
          1. 遍歷監控的所有標的
          2. 找到該標的的所有期貨合約
          3. 按過期時間排序
          4. 保存最近兩個合約（近端和遠端）
        """
        try:
            markets = self.exchange.fetch_markets()
            self._market_cache.clear()
            
            for symbol in StrategyConfig.WATCH_LIST:
                # 篩選該標的的所有USDT永續合約
                futures = [
                    m for m in markets
                    if (m.get('base') == symbol and 
                        m.get('quote') == 'USDT' and 
                        m.get('type') == 'future')
                ]
                
                # 按過期時間排序
                futures_sorted = sorted(futures, key=lambda x: x.get('expiry', float('inf')))
                
                # 保存前兩個合約（近端和遠端）
                if len(futures_sorted) >= 2:
                    self._market_cache[symbol] = futures_sorted[:2]
            
            self._cache_time = time.time()
            logger.debug(f"快取已更新: 包含 {len(self._market_cache)} 個標的的市場數據")
            
        except Exception as e:
            logger.error(f"❌ 快取刷新失敗: {e}")
    
    def _is_cache_fresh(self) -> bool:
        """
        檢查快取是否仍然有效
        
        Returns:
            bool: 快取有效返回True
        """
        return (time.time() - self._cache_time) < StrategyConfig.CACHE_EXPIRY
    
    def _fetch_market_opportunity(self, symbol: str) -> Optional[Dict]:
        """
        獲取單個標的的套利機會數據
        
        計算步驟：
          1. 獲取近端和遠端合約信息
          2. 取得當前價格
          3. 計算價差（遠 - 近 / 近）
          4. 計算剩餘天數
          5. 計算年化APR
          6. 評估風險
          
        Args:
            symbol (str): 標的代碼，如 'BTC'
            
        Returns:
            Dict: 包含機會數據的字典，或 None if 無法計算
        """
        try:
            # 檢查快取中是否有此標的
            if symbol not in self._market_cache:
                logger.debug(f"⚠️  {symbol} 不在快取中，跳過")
                return None
            
            near_contract, far_contract = self._market_cache[symbol]
            
            # ─────────────────────────────────────────────────────────────────
            # 步驟1：獲取價格數據
            # ─────────────────────────────────────────────────────────────────
            try:
                ticker_near = self.exchange.fetch_ticker(near_contract['id'])
                ticker_far = self.exchange.fetch_ticker(far_contract['id'])
            except Exception as e:
                logger.debug(f"❌ {symbol} 無法取得價格: {e}")
                return None
            
            near_price = ticker_near.get('last')
            far_price = ticker_far.get('last')
            
            # 驗證價格數據
            if not ValidationUtils.validate_spread(near_price, far_price, symbol):
                return None
            
            # ─────────────────────────────────────────────────────────────────
            # 步驟2：計算價差
            # ─────────────────────────────────────────────────────────────────
            spread = (far_price - near_price) / near_price
            
            # 實際套利必須有正向價差（遠 > 近）
            if spread <= 0:
                logger.debug(f"⚠️  {symbol} 無正向價差: {spread*100:.3f}%")
                return None
            
            # ─────────────────────────────────────────────────────────────────
            # 步驟3：計算時間價值
            # ─────────────────────────────────────────────────────────────────
            far_expiry_ms = far_contract.get('expiry')
            if not far_expiry_ms:
                logger.warning(f"❌ {symbol} 缺少過期時間")
                return None
            
            days_left = TimeUtils.calculate_days_to_expiry(far_expiry_ms)
            
            # 檢查是否仍有足夠時間價值
            if days_left < StrategyConfig.MIN_DAYS_LEFT:
                logger.debug(f"⚠️  {symbol} 合約即將過期 ({days_left:.1f} 天)")
                return None
            
            # ─────────────────────────────────────────────────────────────────
            # 步驟4：計算年化報酬
            # ─────────────────────────────────────────────────────────────────
            raw_apr = FinanceCalculator.calculate_annual_return(spread, days_left)
            real_apr = FinanceCalculator.calculate_real_apr(raw_apr, days_left)
            
            # ─────────────────────────────────────────────────────────────────
            # 步驟5：風險評估
            # ─────────────────────────────────────────────────────────────────
            volatility = abs(ticker_near.get('percentage', 0)) / 100  # 當日漲跌幅
            risk_score = RiskAssessment.calculate_risk_score(raw_apr, days_left, volatility)
            recommended_leverage = RiskAssessment.recommend_leverage(
                raw_apr, risk_score, days_left,
                base_leverage=StrategyConfig.BASE_LEVERAGE
            )
            
            # ─────────────────────────────────────────────────────────────────
            # 步驟6：組織返回數據
            # ─────────────────────────────────────────────────────────────────
            return {
                'symbol': symbol,
                'near_contract': near_contract['id'],
                'far_contract': far_contract['id'],
                'near_price': near_price,
                'far_price': far_price,
                'spread': spread,
                'days_left': days_left,
                'raw_apr': raw_apr,
                'real_apr': real_apr,
                'volatility': volatility,
                'risk_score': risk_score,
                'recommended_leverage': recommended_leverage,
                'expiry_date': TimeUtils.format_timestamp_readable(far_expiry_ms)
            }
            
        except Exception as e:
            logger.error(f"❌ 計算 {symbol} 機會失敗: {e}")
            return None
    
    def _fetch_account_balance(self) -> Tuple[float, float]:
        """
        獲取帳戶餘額
        
        Returns:
            Tuple[float, float]: (可用USDT, 用於本次交易的資金) 或 (0, 0) if 失敗
        """
        try:
            balance = self.exchange.fetch_balance()
            total_available = balance['USDT']['free']
            
            # 計算本次可用資金（保留70%作為風險緩衝）
            trade_amount = total_available * StrategyConfig.CAPITAL_RATIO
            
            logger.debug(f"帳戶餘額: {total_available:.2f} U | 本次可用: {trade_amount:.2f} U")
            return total_available, trade_amount
            
        except Exception as e:
            logger.error(f"❌ 餘額讀取失敗: {e}")
            return 0.0, 0.0
    
    def _validate_trade_opportunity(self, opp: Dict, trade_amount: float) -> bool:
        """
        驗證交易機會是否符合進場條件
        
        檢查項目：
          1. 真實年化APR > 進場門檻
          2. 風險評分相對較低
          3. 倉位大小合理（不超過最大單筆倉位）
          4. 有足夠的時間價值
          
        Args:
            opp (Dict): 機會數據
            trade_amount (float): 本次交易資金
            
        Returns:
            bool: 符合條件返回True
        """
        symbol = opp['symbol']
        
        # 檢查1：年化APR
        if opp['real_apr'] < StrategyConfig.ENTRY_APR_THRESHOLD:
            logger.debug(
                f"⏭️  {symbol}: 年化APR不足 "
                f"({opp['real_apr']*100:.1f}% < {StrategyConfig.ENTRY_APR_THRESHOLD*100:.1f}%)"
            )
            return False
        
        # 檢查2：風險評分
        if opp['risk_score'] > 70:  # 風險過高
            logger.warning(f"⏭️  {symbol}: 風險過高 (評分: {opp['risk_score']:.1f})")
            return False
        
        # 檢查3：倉位限制
        position_size = trade_amount * opp['recommended_leverage']
        if position_size > (self._fetch_account_balance()[0] * StrategyConfig.MAX_SINGLE_POSITION):
            logger.warning(f"⏭️  {symbol}: 倉位過大，超過限制")
            return False
        
        # 檢查4：時間價值
        if opp['days_left'] < StrategyConfig.MIN_DAYS_LEFT:
            logger.warning(f"⏭️  {symbol}: 時間價值不足 ({opp['days_left']:.1f} 天)")
            return False
        
        return True
    
    def _place_order(self, opp: Dict, quantity: float) -> bool:
        """
        執行交易下單
        
        邏輯：
          1. 在近端合約上做多（買入）
          2. 在遠端合約上做空（賣出）
          3. 兩個訂單同時發送以確保數量一致
          
        Args:
            opp (Dict): 機會數據
            quantity (float): 交易數量
            
        Returns:
            bool: 下單成功返回True
        """
        try:
            logger.info(f"🔥 準備下單: {opp['symbol']}")
            logger.info(f"   近端(買): {opp['near_contract']} × {quantity:.4f}")
            logger.info(f"   遠端(賣): {opp['far_contract']} × {quantity:.4f}")
            logger.info(f"   預期獲利: {opp['spread']*100:.3f}% (年化: {opp['real_apr']*100:.1f}%)")
            
            # 下單買入近端合約
            buy_order = self.exchange.create_market_buy_order(
                opp['near_contract'],
                quantity
            )
            logger.debug(f"✅ 買入訂單已提交: ID {buy_order['id']}")
            
            # 下單賣出遠端合約（稍後為了避免訂單不一致）
            time.sleep(0.5)  # 短暫延遲
            sell_order = self.exchange.create_market_sell_order(
                opp['far_contract'],
                quantity
            )
            logger.debug(f"✅ 賣出訂單已提交: ID {sell_order['id']}")
            
            return True
            
        except Exception as e:
            logger.error(f"❌ 下單失敗: {e}")
            return False
    
    def _record_trade(self, opp: Dict, total_balance: float, trade_amount: float) -> None:
        """
        記錄交易到報告文件
        
        Args:
            opp (Dict): 機會數據
            total_balance (float): 當前總資產
            trade_amount (float): 本次交易資金
        """
        expected_profit = FinanceCalculator.calculate_expected_profit(
            trade_amount,
            opp['spread'],
            opp['recommended_leverage']
        )
        
        trade_record = {
            "時間": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "幣種": opp['symbol'],
            "類別": "日曆套利",
            "近端合約": opp['near_contract'],
            "遠端合約": opp['far_contract'],
            "原始收益率(年化%)": f"{opp['raw_apr']*100:.2f}",
            "槓桿倍數": f"{opp['recommended_leverage']:.2f}",
            "槓桿後收益率(年化%)": f"{opp['real_apr']*100:.2f}",
            "合約期限(天)": f"{opp['days_left']:.1f}",
            "單筆進場資金(U)": f"{trade_amount:.2f}",
            "預計獲利(U)": f"{expected_profit:.2f}",
            "當前總資產(U)": f"{total_balance:.2f}",
            "合約過期日": opp['expiry_date'],
            "備註": f"風險評分: {opp['risk_score']:.0f}, 波動率: {opp['volatility']*100:.2f}%"
        }
        
        self.reporter.log_trade(trade_record)
    
    def _print_scan_summary(self, opportunities: list) -> None:
        """
        打印掃描結果摘要
        
        Args:
            opportunities (list): 所有符合條件的機會列表
        """
        if not opportunities:
            logger.info("📊 本輪掃描: 無符合條件的機會")
            return
        
        logger.info(f"📊 本輪掃描: 發現 {len(opportunities)} 個機會")
        for opp in opportunities:
            logger.info(
                f"   {opp['symbol']:6} | "
                f"年化: {opp['real_apr']*100:5.1f}% | "
                f"價差: {opp['spread']*100:5.3f}% | "
                f"天數: {opp['days_left']:5.1f} | "
                f"風險: {opp['risk_score']:5.0f}/100"
            )
    
    def _countdown(self, seconds: int) -> None:
        """
        倒數計時器
        
        Args:
            seconds (int): 倒數秒數
        """
        while seconds > 0:
            print(f"\r⏳ 等待中... {seconds:3d} 秒", end="", flush=True)
            time.sleep(1)
            seconds -= 1
        print("\r" + " " * 30 + "\r", end="")
    
    def run(self) -> None:
        """
        主運行循環
        
        流程：
          1. 檢查快取是否需要刷新
          2. 掃描所有監控標的
          3. 識別最佳機會
          4. 驗證並執行交易
          5. 等待下一個週期
        """
        logger.info("=" * 70)
        logger.info("🚀 日曆套利交易機器人啟動")
        logger.info("=" * 70)
        
        try:
            while True:
                self._loop_count += 1
                current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                logger.info(f"\n【循環 #{self._loop_count}】{current_time}")
                
                # ─────────────────────────────────────────────────────────────
                # 步驟1：刷新市場數據
                # ─────────────────────────────────────────────────────────────
                if not self._is_cache_fresh():
                    self._refresh_market_cache()
                
                # ─────────────────────────────────────────────────────────────
                # 步驟2：掃描所有標的
                # ─────────────────────────────────────────────────────────────
                opportunities = []
                for symbol in StrategyConfig.WATCH_LIST:
                    opp = self._fetch_market_opportunity(symbol)
                    if opp:
                        opportunities.append(opp)
                
                # ─────────────────────────────────────────────────────────────
                # 步驟3：識別最佳機會（選擇年化APR最高的）
                # ─────────────────────────────────────────────────────────────
                self._print_scan_summary(opportunities)
                
                if not opportunities:
                    logger.info("⏸️  無任何機會，等待下個週期...")
                    self._countdown(StrategyConfig.SCAN_INTERVAL)
                    continue
                
                best_opp = max(opportunities, key=lambda x: x['real_apr'])
                
                # ─────────────────────────────────────────────────────────────
                # 步驟4：驗證最佳機會是否符合進場條件
                # ─────────────────────────────────────────────────────────────
                total_balance, trade_amount = self._fetch_account_balance()
                
                if not self._validate_trade_opportunity(best_opp, trade_amount):
                    logger.info("⏸️  最佳機會未達進場條件，等待下個週期...")
                    self._countdown(StrategyConfig.SCAN_INTERVAL)
                    continue
                
                # ─────────────────────────────────────────────────────────────
                # 步驟5：計算下單數量並檢查最小訂單量
                # ─────────────────────────────────────────────────────────────
                position_amount = trade_amount * best_opp['recommended_leverage']
                quantity = position_amount / best_opp['near_price']
                
                # 驗證最小訂單量
                try:
                    near_market = self.exchange.market(best_opp['near_contract'])
                    far_market = self.exchange.market(best_opp['far_contract'])
                    
                    min_near = near_market['limits']['amount']['min']
                    min_far = far_market['limits']['amount']['min']
                    
                    if quantity < min_near or quantity < min_far:
                        logger.warning(
                            f"⏭️  下單量 {quantity:.4f} 低於交易所限制 "
                            f"(近端: {min_near}, 遠端: {min_far})"
                        )
                        self._countdown(StrategyConfig.SCAN_INTERVAL)
                        continue
                        
                except Exception as e:
                    logger.error(f"❌ 最小訂單量檢查失敗: {e}")
                    self._countdown(StrategyConfig.SCAN_INTERVAL)
                    continue
                
                # ─────────────────────────────────────────────────────────────
                # 步驟6：執行交易
                # ─────────────────────────────────────────────────────────────
                if self._place_order(best_opp, quantity):
                    self._trades_executed += 1
                    self._record_trade(best_opp, total_balance, trade_amount)
                    logger.info(
                        f"✅ 交易執行成功 | "
                        f"total_executed: {self._trades_executed}"
                    )
                else:
                    logger.warning("⚠️  交易執行失敗，下次重試")
                
                # ─────────────────────────────────────────────────────────────
                # 步驟7：等待下一個掃描週期
                # ─────────────────────────────────────────────────────────────
                self._countdown(StrategyConfig.SCAN_INTERVAL)
                
        except KeyboardInterrupt:
            logger.info("\n\n👋 用戶中斷運行")
            self._print_final_stats()
        except Exception as e:
            logger.critical(f"💥 程式發生致命錯誤: {e}", exc_info=True)
            sys.exit(1)
    
    def _print_final_stats(self) -> None:
        """打印最終統計信息"""
        logger.info("\n" + "=" * 70)
        logger.info("📈 運行統計")
        logger.info("=" * 70)
        logger.info(f"總循環次數: {self._loop_count}")
        logger.info(f"成功交易次數: {self._trades_executed}")
        
        # 獲取並顯示績效摘要
        summary = self.reporter.get_performance_summary()
        if summary:
            logger.info(f"累計盈利: {summary['總盈利(U)']} U")
            logger.info(f"平均年化: {summary['平均年化(%)']}%")
        
        logger.info(f"詳細記錄: {summary['報告文件']}" if summary else "無交易記錄")
        logger.info("=" * 70)


# ============================================================================
# 程式入口
# ============================================================================
if __name__ == "__main__":
    bot = CalendarSpreadBot()
    bot.run()
