<!doctype html>
<html lang="ja">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>仕入価格計算</title>
  <style>
    :root { --bg:#0b0f19; --card:#111827; --muted:#9ca3af; --text:#e5e7eb; --line:#1f2937; }
    body { margin:0; font-family: system-ui, -apple-system, Segoe UI, Roboto, "Noto Sans JP", sans-serif; background:var(--bg); color:var(--text); }
    .wrap { max-width: 920px; margin: 0 auto; padding: 24px; }
    .title { font-size: 22px; font-weight: 700; margin: 0 0 10px; }
    .sub { margin: 0 0 18px; color: var(--muted); font-size: 13px; line-height: 1.5; }
    .grid { display:grid; grid-template-columns: 1fr; gap: 14px; }
    @media (min-width: 860px) { .grid { grid-template-columns: 1fr 1fr; } }
    .card { background:var(--card); border:1px solid var(--line); border-radius: 16px; padding: 16px; }
    .card h2 { font-size: 14px; margin: 0 0 10px; color: var(--muted); font-weight: 600; }
    .row { display:flex; gap: 10px; align-items: end; flex-wrap: wrap; }
    .field { flex:1; min-width: 220px; }
    label { display:block; font-size: 12px; color: var(--muted); margin: 0 0 6px; }
    input[type="number"] {
      width:100%; padding: 12px 12px; border-radius: 12px;
      border:1px solid var(--line); background:#0b1220; color: var(--text);
      font-size: 16px; outline: none;
    }
    input[type="number"]:focus { border-color:#334155; }
    .hint { font-size: 12px; color: var(--muted); margin-top: 6px; }
    table { width:100%; border-collapse: collapse; }
    td { padding: 10px 0; border-bottom: 1px solid var(--line); vertical-align: top; }
    td:first-child { color: var(--muted); font-size: 13px; }
    td:last-child { text-align:right; font-variant-numeric: tabular-nums; }
    .big {
      font-size: 22px; font-weight: 800; padding-top: 14px;
      border-bottom: none;
    }
    .tag {
      display:inline-block; font-size: 11px; color: var(--muted);
      border:1px solid var(--line); padding: 3px 8px; border-radius: 999px;
      margin-left: 8px;
    }
    .warn { color:#fca5a5; font-size: 12px; margin-top: 10px; line-height: 1.5; }
    .muted { color: var(--muted); }
    .foot { margin-top: 16px; font-size: 12px; color: var(--muted); }
  </style>
</head>
<body>
  <div class="wrap">
    <h1 class="title">仕入価格計算（Webアプリ）</h1>
    <p class="sub">
      入力：出口価格・リフォーム費用 → 自動計算。<br>
      Excel準拠（利益10%、売却仲介=3.3%+66,000、取得費用=800,000）。B8（仕入仲介）はベースがマイナスにならないようガードしています。
    </p>

    <div class="grid">
      <div class="card">
        <h2>入力</h2>
        <div class="row">
          <div class="field">
            <label for="exitPrice">出口目安価格（円）</label>
            <input id="exitPrice" type="number" min="0" step="10000" value="25000000" />
            <div class="hint">例：25,000,000</div>
          </div>
          <div class="field">
            <label for="reformCost">リフォーム費用（円）</label>
            <input id="reformCost" type="number" min="0" step="10000" value="5000000" />
            <div class="hint">例：5,000,000</div>
          </div>
        </div>

        <div class="foot">
          <div>固定値：</div>
          <div>・想定利益率：<span id="profitRateLabel">10%</span></div>
          <div>・取得費用：<span id="acquisitionCostLabel">800,000円</span></div>
        </div>
      </div>

      <div class="card">
        <h2>計算結果</h2>
        <table>
          <tr><td>想定利益（B3）</td><td id="profit"></td></tr>
          <tr><td>売却仲介手数料（B4）</td><td id="sellBrokerFee"></td></tr>
          <tr><td>リフォーム費用（B5）</td><td id="reformCostOut"></td></tr>
          <tr><td>取得費用（B6）</td><td id="acquisitionCostOut"></td></tr>
          <tr><td>概算費用（B7）</td><td id="roughCost"></td></tr>

          <tr>
            <td>
              仕入仲介手数料（B8）
              <span class="tag">ガードあり</span>
            </td>
            <td id="buyBrokerFee"></td>
          </tr>

          <tr><td>費用総額（B9）</td><td id="totalCost"></td></tr>
          <tr><td class="big">仕入目安価格（B10）</td><td class="big" id="buyPrice"></td></tr>
        </table>

        <div id="warn" class="warn" style="display:none;"></div>
      </div>
    </div>
  </div>

  <script>
    // ===== Excel準拠 固定値 =====
    const PROFIT_RATE = 0.10;          // B3 = B2 * 0.1
    const BROKER_RATE = 0.033;         // 3.3%
    const BROKER_FIXED = 66000;        // + 66,000
    const ACQUISITION_COST = 800000;   // B6 固定（Excelの入力値）

    const elExitPrice = document.getElementById('exitPrice');
    const elReformCost = document.getElementById('reformCost');

    const out = {
      profit: document.getElementById('profit'),
      sellBrokerFee: document.getElementById('sellBrokerFee'),
      reformCostOut: document.getElementById('reformCostOut'),
      acquisitionCostOut: document.getElementById('acquisitionCostOut'),
      roughCost: document.getElementById('roughCost'),
      buyBrokerFee: document.getElementById('buyBrokerFee'),
      totalCost: document.getElementById('totalCost'),
      buyPrice: document.getElementById('buyPrice'),
      warn: document.getElementById('warn'),
      profitRateLabel: document.getElementById('profitRateLabel'),
      acquisitionCostLabel: document.getElementById('acquisitionCostLabel')
    };

    out.profitRateLabel.textContent = `${Math.round(PROFIT_RATE * 100)}%`;
    out.acquisitionCostLabel.textContent = yen(ACQUISITION_COST);

    function yen(n) {
      // NaNガード
      const v = Number.isFinite(n) ? n : 0;
      return new Intl.NumberFormat('ja-JP', { style: 'currency', currency: 'JPY', maximumFractionDigits: 0 }).format(v);
    }

    function numFromInput(inputEl) {
      const v = Number(inputEl.value);
      return Number.isFinite(v) ? v : 0;
    }

    function calc() {
      const exitPrice = Math.max(0, numFromInput(elExitPrice));
      const reformCost = Math.max(0, numFromInput(elReformCost));

      // B3
      const profit = exitPrice * PROFIT_RATE;

      // B4
      const sellBrokerFee = exitPrice * BROKER_RATE + BROKER_FIXED;

      // B5, B6
      const acquisitionCost = ACQUISITION_COST;

      // B7 = SUM(B3:B6)
      const roughCost = profit + sellBrokerFee + reformCost + acquisitionCost;

      // B8 = (B2 - B7)*0.033 + 66000
      // ガード：ベースがマイナスなら 0 とする（負の仲介手数料を防ぐ）
      const buyBrokerBase = Math.max(0, exitPrice - roughCost);
      const buyBrokerFee = buyBrokerBase * BROKER_RATE + BROKER_FIXED;

      // B9 = SUM(B7:B8)
      const totalCost = roughCost + buyBrokerFee;

      // B10 = B2 - B9
      const buyPrice = exitPrice - totalCost;

      // 出力
      out.profit.textContent = yen(profit);
      out.sellBrokerFee.textContent = yen(sellBrokerFee);
      out.reformCostOut.textContent = yen(reformCost);
      out.acquisitionCostOut.textContent = yen(acquisitionCost);
      out.roughCost.textContent = yen(roughCost);
      out.buyBrokerFee.textContent = yen(buyBrokerFee);
      out.totalCost.textContent = yen(totalCost);
      out.buyPrice.textContent = yen(buyPrice);

      // 注意表示（仕入目安がマイナスなど）
      const warnings = [];
      if (exitPrice === 0) warnings.push("出口価格が0円です。入力してください。");
      if (buyBrokerBase === 0 && exitPrice - roughCost < 0) {
        warnings.push("概算費用（B7）が出口価格を上回ったため、仕入仲介（B8）の計算ベースを0でガードしました。");
      }
      if (buyPrice < 0) {
        warnings.push("仕入目安価格（B10）がマイナスです。条件（出口価格/リフォーム費用など）を見直してください。");
      }

      if (warnings.length) {
        out.warn.style.display = "block";
        out.warn.innerHTML = warnings.map(s => `・${escapeHtml(s)}`).join("<br>");
      } else {
        out.warn.style.display = "none";
        out.warn.textContent = "";
      }
    }

    function escapeHtml(str) {
      return String(str)
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
    }

    // イベント（入力した瞬間に更新）
    elExitPrice.addEventListener('input', calc);
    elReformCost.addEventListener('input', calc);

    // 初回表示
    calc();
  </script>
</body>
</html># stocking-calculation