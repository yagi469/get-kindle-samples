(() => {
  "use strict";

  // 対象 ASIN の配列（HTML のコピーボタンや --copy-points-js から自動注入されます）
  const TARGET_ASINS = [];
  // 1回の実行でチェックする最大件数（0 で無制限）
  const MAX_COUNT = 100;
  // 同時実行ワーカー数（高くしすぎると 429/CAPTCHA が起きやすくなります）
  const CONCURRENCY = 4;
  // 各ワーカーのリクエスト間ランダム待機時間（ミリ秒）
  const MIN_DELAY_MS = 250;
  const MAX_DELAY_MS = 500;
  // 50%還元対象とみなすしきい値（端数切り捨てを考慮）
  const HIGH_POINT_THRESHOLD = 45;
  // セール対象とみなす割引率しきい値（%）
  const SALE_DISCOUNT_THRESHOLD = 20;

  const ORIGIN = location.origin;

  function sleep(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  function randomDelayMs() {
    const min = Math.min(MIN_DELAY_MS, MAX_DELAY_MS);
    const max = Math.max(MIN_DELAY_MS, MAX_DELAY_MS);
    return Math.floor(min + Math.random() * (max - min + 1));
  }

  function isCaptchaPage(html) {
    if (!html) return false;
    return (
      html.includes("validateCaptcha") ||
      html.includes("opfcaptcha") ||
      html.includes("Robot Check") ||
      html.includes("文字を入力してください")
    );
  }

  function extractYenPrice(text) {
    if (!text) return null;
    const matchYen = text.match(/[¥￥]\s*(\d[\d,]*)/);
    if (matchYen) {
      const num = parseInt(matchYen[1].replace(/,/g, ""), 10);
      return Number.isFinite(num) && num >= 0 ? num : null;
    }
    const matchSuffix = text.match(/(\d[\d,]*)\s*円/);
    if (matchSuffix) {
      const num = parseInt(matchSuffix[1].replace(/,/g, ""), 10);
      return Number.isFinite(num) && num >= 0 ? num : null;
    }
    return null;
  }

  function extractWholeNumber(text) {
    if (!text) return null;
    const match = text.replace(/\s+/g, "").match(/(\d[\d,]*)/);
    if (!match) return null;
    const num = parseInt(match[1].replace(/,/g, ""), 10);
    return Number.isFinite(num) && num >= 0 ? num : null;
  }

  function detectKindlePlus(doc) {
    const scopeSelectors = [
      "#rightCol",
      "#buybox",
      "#ebooksInstantOrderUpdate_feature_div",
      "#tmmSwatches .swatchElement.selected",
      "#corePriceDisplay_desktop_feature_div",
    ];
    const scopes = [];
    for (const sel of scopeSelectors) {
      const el = doc.querySelector(sel);
      if (el) scopes.push(el);
    }

    // 1. ボタン／フォーム要素（最も確実なシグナル）
    const borrowSelectors = [
      "#borrow-button",
      "#oneClickBorrow",
      'input[name="submit.borrow"]',
      'form[action*="borrow"]',
      '[id*="ku-enroll" i]',
    ];
    for (const scope of scopes) {
      for (const bsel of borrowSelectors) {
        if (scope.querySelector(bsel)) {
          return { matched: true, reason: `borrow:${bsel}` };
        }
      }
    }

    // 2. ロゴ画像 alt / aria-label / アイコンクラス
    const reAttr = /kindle\s*[+＋]|kindle\s*(?:unlimited|plus)/i;
    for (const scope of scopes) {
      const attrs = scope.querySelectorAll("img[alt], [aria-label], i[class]");
      for (const node of attrs) {
        const alt = node.getAttribute("alt") || "";
        const aria = node.getAttribute("aria-label") || "";
        const cls = node.getAttribute("class") || "";
        if (reAttr.test(alt)) {
          return { matched: true, reason: `alt:${alt.slice(0, 40)}` };
        }
        if (reAttr.test(aria)) {
          return { matched: true, reason: `aria:${aria.slice(0, 40)}` };
        }
        if (/a-icon-kindle-unlimited|kindle-plus|kindle_plus/i.test(cls)) {
          return { matched: true, reason: `class:${cls.slice(0, 40)}` };
        }
      }
    }

    // 3. 商品メイン領域のテキスト
    const reText = /Kindle\s*[+＋]|キンドルプラス|Kindle\s+Unlimited|読み放題で読む|読み放題対象/i;
    for (const scope of scopes) {
      const text = (scope.textContent || "").replace(/\s+/g, " ").trim();
      if (!text) continue;
      const m = text.match(reText);
      if (m) {
        return { matched: true, reason: `text:${m[0]}` };
      }
    }

    return { matched: false, reason: "" };
  }

  function parseProductHtml(html, asin) {
    const checkedAt = new Date().toISOString();
    // 巨大な <script>/<style> を事前除去して DOMParser の負荷を大幅に削減
    const lightHtml = String(html || "")
      .replace(/<script\b[\s\S]*?<\/script>/gi, "")
      .replace(/<style\b[\s\S]*?<\/style>/gi, "");
    const doc = new DOMParser().parseFromString(lightHtml, "text/html");

    const priceSelectors = [
      "#kindle-price",
      "#ebooks-price",
      "#tmmSwatches .swatchElement.selected .slot-price",
      "#tmmSwatches .swatchElement.selected .a-color-price",
      "#ebooksInstantOrderUpdate_feature_div .a-price:not(.a-text-price) .a-offscreen",
      "#ebooksInstantOrderUpdate_feature_div .a-price:not(.a-text-price) .a-price-whole",
      "#ebooksInstantOrderUpdate_feature_div .a-color-price",
      "#corePriceDisplay_desktop_feature_div .a-price:not(.a-text-price) .a-offscreen",
      "#corePriceDisplay_desktop_feature_div .a-price:not(.a-text-price) .a-price-whole",
      "#corePrice_feature_div .a-price:not(.a-text-price) .a-offscreen",
      "#buybox .a-price:not(.a-text-price) .a-offscreen",
      "#buybox .a-price:not(.a-text-price) .a-price-whole",
      "#buybox .a-color-price",
    ];

    let priceYen = null;
    for (const sel of priceSelectors) {
      const el = doc.querySelector(sel);
      if (!el) continue;
      if (el.closest && el.closest(".a-text-price")) continue;
      const raw = el.textContent || "";
      const val = sel.includes(".a-price-whole")
        ? extractWholeNumber(raw)
        : extractYenPrice(raw);
      if (val !== null) {
        priceYen = val;
        break;
      }
    }

    if (priceYen === null) {
      const displayedPriceInput = doc.querySelector('input[name="displayedPrice"]');
      if (displayedPriceInput) {
        const val = extractWholeNumber(displayedPriceInput.getAttribute("value") || "");
        if (val !== null) {
          priceYen = val;
        }
      }
    }

    const pointSelectors = [
      ".loyalty-points",
      "#tmmSwatches .swatchElement.selected",
      "#ebooksInstantOrderUpdate_feature_div",
      "#buybox",
      "#corePriceDisplay_desktop_feature_div",
    ];

    let points = null;
    let pointRate = null;
    let rawPointText = "";

    const reWithRate = /(\d[\d,]*)\s*(?:pt|ポイント)\s*[（(]\s*(\d{1,3})\s*%\s*[）)]/i;
    const reEarned = /獲得ポイント[^0-9]{0,20}(\d[\d,]*)\s*(?:pt|ポイント)/i;
    const reSimplePt = /(\d[\d,]*)\s*(?:pt|ポイント)/i;

    for (const sel of pointSelectors) {
      const els = doc.querySelectorAll(sel);
      for (const el of els) {
        const text = (el.textContent || "").replace(/\s+/g, " ").trim();
        if (!text) continue;

        const m1 = text.match(reWithRate);
        if (m1) {
          points = parseInt(m1[1].replace(/,/g, ""), 10);
          pointRate = parseInt(m1[2], 10);
          rawPointText = m1[0];
          break;
        }

        const m2 = text.match(reEarned);
        if (m2) {
          points = parseInt(m2[1].replace(/,/g, ""), 10);
          rawPointText = m2[0];
          break;
        }

        if (sel === ".loyalty-points") {
          const m3 = text.match(reSimplePt);
          if (m3) {
            points = parseInt(m3[1].replace(/,/g, ""), 10);
            rawPointText = m3[0];
            break;
          }
        }
      }
      if (points !== null) break;
    }

    if (pointRate === null && points !== null && points > 0 && priceYen !== null && priceYen > 0) {
      pointRate = Math.round((points / priceYen) * 100);
    }

    if (points === null && priceYen !== null) {
      points = 0;
      pointRate = 0;
    }

    const kuResult = detectKindlePlus(doc);
    const isKu = kuResult.matched;

    const status = priceYen !== null || points !== null || isKu ? "ok" : "unavailable";

    // 通常／参考価格（取り消し線価格）の抽出
    const listPriceSelectors = [
      "#ebooksInstantOrderUpdate_feature_div .a-text-price .a-offscreen",
      "#buybox .a-text-price .a-offscreen",
      "#corePrice_feature_div .a-text-price .a-offscreen",
      ".basisPrice .a-text-price .a-offscreen",
      "#buybox .a-text-strike",
      "#ebooksInstantOrderUpdate_feature_div .a-text-strike",
      "#tmmSwatches .swatchElement.selected .a-text-strike",
    ];
    let listPriceYen = null;
    for (const sel of listPriceSelectors) {
      const els = doc.querySelectorAll(sel);
      for (const el of els) {
        const val = extractYenPrice(el.textContent || "");
        if (val !== null && (priceYen === null || val > priceYen)) {
          listPriceYen = val;
          break;
        }
      }
      if (listPriceYen !== null) break;
    }

    // 割引率（%）の抽出
    const discountSelectors = [
      ".savingsPercentage",
      "#buybox",
      "#ebooksInstantOrderUpdate_feature_div",
      "#corePriceDisplay_desktop_feature_div",
      "#tmmSwatches .swatchElement.selected",
    ];
    let discountRate = null;
    const reSavingsPct = /-?\s*(\d{1,2})\s*%/;
    const rePctOff = /(\d{1,2})\s*%\s*(?:OFF|オフ|割引|引き)/i;
    const reYenPct = /円\s*[（(]\s*(\d{1,2})\s*%\s*(?:OFF|オフ|割引)?\s*[）)]/i;

    for (const sel of discountSelectors) {
      const els = doc.querySelectorAll(sel);
      for (const el of els) {
        const text = (el.textContent || "").replace(/\s+/g, " ").trim();
        if (!text) continue;
        if (sel === ".savingsPercentage") {
          const m = text.match(reSavingsPct);
          if (m) {
            discountRate = parseInt(m[1], 10);
            break;
          }
        }
        const mOff = text.match(rePctOff);
        if (mOff) {
          discountRate = parseInt(mOff[1], 10);
          break;
        }
        const mYen = text.match(reYenPct);
        if (mYen) {
          discountRate = parseInt(mYen[1], 10);
          break;
        }
      }
      if (discountRate !== null) break;
    }

    if (
      discountRate === null &&
      listPriceYen !== null &&
      priceYen !== null &&
      listPriceYen > priceYen
    ) {
      discountRate = Math.round(((listPriceYen - priceYen) / listPriceYen) * 100);
    }

    // セール種別ラベルの検出（常時表示されるバナー文言を避け、バッジ領域に限定）
    const dealSelectors = [
      "#dealBadge_feature_div",
      ".dealBadge",
      "#ebooksInstantOrderUpdate_feature_div .a-badge",
      "#corePriceDisplay_desktop_feature_div .a-badge",
      "#corePriceDisplay_desktop_feature_div .dealBadge",
    ];
    const dealKeywords = [
      "タイムセール",
      "日替わりセール",
      "月替わりセール",
      "期間限定セール",
      "Kindle本セール",
      "スマイルSALE",
      "プライムデー",
      "ブラックフライデー",
    ];
    let explicitDealBadge = "";
    for (const sel of dealSelectors) {
      const els = doc.querySelectorAll(sel);
      for (const el of els) {
        const text = (el.textContent || "").replace(/\s+/g, " ").trim();
        if (!text) continue;
        for (const kw of dealKeywords) {
          if (text.includes(kw)) {
            explicitDealBadge = kw;
            break;
          }
        }
        if (explicitDealBadge) break;
      }
      if (explicitDealBadge) break;
    }

    const isOnSale =
      Boolean(explicitDealBadge) ||
      (typeof discountRate === "number" && discountRate >= SALE_DISCOUNT_THRESHOLD);

    let saleLabel = explicitDealBadge;
    if (!saleLabel && isOnSale && typeof discountRate === "number" && discountRate > 0) {
      saleLabel = `${discountRate}% OFF`;
    } else if (explicitDealBadge && typeof discountRate === "number" && discountRate > 0) {
      saleLabel = `${explicitDealBadge} (${discountRate}% OFF)`;
    }

    return {
      asin,
      price_yen: priceYen,
      list_price_yen: listPriceYen,
      discount_rate: discountRate,
      is_on_sale: isOnSale,
      sale_label: saleLabel,
      points,
      point_rate: pointRate,
      is_kindle_plus: isKu,
      is_ku: isKu,
      kindle_plus_reason: kuResult.reason,
      checked_at: checkedAt,
      status,
      raw_point_text: rawPointText,
    };
  }

  function downloadJson(obj, filename) {
    const jsonText = JSON.stringify(obj, null, 2);
    const blob = new Blob([jsonText], { type: "application/json;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  async function main() {
    if (!location.hostname.includes("amazon.")) {
      console.error(
        "[Kindleポイント確認] www.amazon.co.jp にログインした状態でページを開き、Console で実行してください。"
      );
      return;
    }

    const uniqueAsins = Array.from(
      new Set(
        (Array.isArray(TARGET_ASINS) ? TARGET_ASINS : [])
          .map((x) => String(x || "").trim().toUpperCase())
          .filter(Boolean)
      )
    );

    if (uniqueAsins.length === 0) {
      console.error(
        "[Kindleポイント確認] TARGET_ASINS が空です。\n" +
          "kindle_samples.html の「未確認のポイント取得JSをコピー」ボタンを押すか、\n" +
          "以下を実行して ASIN 埋め込み済みの JS を取得してください:\n" +
          "  python lister.py --copy-points-js"
      );
      return;
    }

    const targets =
      MAX_COUNT > 0 ? uniqueAsins.slice(0, MAX_COUNT) : uniqueAsins;
    const workerCount = Math.max(1, Math.min(Number(CONCURRENCY) || 1, targets.length));

    console.log(
      `[Kindleポイント確認] 開始: ${targets.length} 件（候補 ${uniqueAsins.length} 件 / ${workerCount}並列 / 待機 ${MIN_DELAY_MS}〜${MAX_DELAY_MS}ms）`
    );
    console.log(
      "[Kindleポイント確認] 途中で止めて保存したい場合は Console で stopKindlePoints() と入力してください。"
    );

    const results = {};
    let highCount = 0;
    let saleCount = 0;
    let kuCount = 0;
    let okCount = 0;
    let doneCount = 0;
    let cursor = 0;
    let stoppedByGate = false;
    let stoppedByUser = false;
    const startedAt = Date.now();

    window.stopKindlePoints = () => {
      stoppedByUser = true;
      console.warn("[Kindleポイント確認] 停止リクエストを受け付けました。現在の処理が終わり次第、途中保存します...");
    };

    function logProgress() {
      const elapsedSec = Math.max(0.1, (Date.now() - startedAt) / 1000);
      const rate = doneCount / elapsedSec;
      const remainSec = rate > 0 ? Math.round((targets.length - doneCount) / rate) : 0;
      console.log(
        `[Kindleポイント確認] 進捗: ${doneCount}/${targets.length} 件 (経過 ${Math.round(elapsedSec)}秒 / 残り約 ${remainSec}秒 / 🔥50%還元: ${highCount}件 / 🏷️セール: ${saleCount}件 / 📚Kindle+: ${kuCount}件)`
      );
    }

    async function worker() {
      while (!stoppedByGate && !stoppedByUser) {
        const idx = cursor++;
        if (idx >= targets.length) break;

        const asin = targets[idx];
        const url = `${ORIGIN}/dp/${encodeURIComponent(asin)}`;

        let res;
        try {
          res = await fetch(url, { credentials: "include" });
        } catch (err) {
          console.warn(`[Kindleポイント確認] (${idx + 1}/${targets.length}) ${asin} 通信エラー: ${err.message}`);
          results[asin] = {
            asin,
            price_yen: null,
            points: null,
            point_rate: null,
            is_ku: false,
            checked_at: new Date().toISOString(),
            status: "error",
            raw_point_text: String(err.message || ""),
          };
          doneCount++;
          if (doneCount === 1 || doneCount % 10 === 0 || doneCount === targets.length) {
            logProgress();
          }
          continue;
        }

        if (res.status === 429 || res.status === 503) {
          if (!stoppedByGate) {
            console.warn(
              `[Kindleポイント確認] HTTP ${res.status} を検出したため安全のため中断します（取得済み分を保存します）。`
            );
          }
          stoppedByGate = true;
          break;
        }

        if (!res.ok) {
          console.warn(`[Kindleポイント確認] (${idx + 1}/${targets.length}) ${asin} HTTP ${res.status}`);
          results[asin] = {
            asin,
            price_yen: null,
            points: null,
            point_rate: null,
            is_ku: false,
            checked_at: new Date().toISOString(),
            status: `http_${res.status}`,
            raw_point_text: "",
          };
          doneCount++;
          if (doneCount === 1 || doneCount % 10 === 0 || doneCount === targets.length) {
            logProgress();
          }
        } else {
          const html = await res.text();
          if (isCaptchaPage(html)) {
            if (!stoppedByGate) {
              console.warn(
                "[Kindleポイント確認] CAPTCHA／アクセス確認画面を検出したため安全のため中断します（取得済み分を保存します）。"
              );
            }
            stoppedByGate = true;
            break;
          }

          const parsed = parseProductHtml(html, asin);
          results[asin] = parsed;
          if (parsed.status === "ok") okCount++;
          doneCount++;

          const isHigh =
            typeof parsed.point_rate === "number" &&
            parsed.point_rate >= HIGH_POINT_THRESHOLD;
          const isSale = Boolean(parsed.is_on_sale);
          const isKu = Boolean(parsed.is_kindle_plus || parsed.is_ku);
          if (isHigh) highCount++;
          if (isSale) saleCount++;
          if (isKu) kuCount++;

          if (isHigh || isSale || isKu) {
            const tags = [];
            if (isHigh) tags.push(`🔥 ${parsed.point_rate}%還元`);
            if (isSale) tags.push(`🏷️ ${parsed.sale_label || "セール"}`);
            if (isKu) tags.push("📚 Kindle+");
            console.log(
              `%c[${tags.join(" / ")}] (${doneCount}/${targets.length}) ${asin} ¥${parsed.price_yen ?? "?"} / +${parsed.points ?? "?"}pt`,
              "color:#c2410c;font-weight:bold;"
            );
          }

          if (doneCount === 1 || doneCount % 10 === 0 || doneCount === targets.length) {
            logProgress();
          }
        }

        if (!stoppedByGate && !stoppedByUser && cursor < targets.length) {
          await sleep(randomDelayMs());
        }
      }
    }

    await Promise.all(Array.from({ length: workerCount }, () => worker()));
    const elapsedTotalSec = Math.round((Date.now() - startedAt) / 1000);

    const output = {
      schema_version: 1,
      source: "amazon_dp_points",
      updated_at: new Date().toISOString(),
      origin: ORIGIN,
      stopped_by_gate: stoppedByGate,
      stopped_by_user: stoppedByUser,
      items: results,
    };

    const filename = "kindle_points.json";
    downloadJson(output, filename);

    const statusLabel = stoppedByGate
      ? "安全中断（途中保存完了）"
      : stoppedByUser
        ? "手動停止（途中保存完了）"
        : "完了！";
    console.log("========================================");
    console.log(
      `[Kindleポイント確認] ${statusLabel} ${filename} をダウンロードしました。（所要: ${elapsedTotalSec}秒）`
    );
    console.log(`  チェック件数  : ${Object.keys(results).length} 件（取得成功: ${okCount} 件）`);
    console.log(`  🔥 ${HIGH_POINT_THRESHOLD}%以上還元: ${highCount} 件`);
    console.log(`  🏷️ セール対象  : ${saleCount} 件`);
    console.log(`  📚 Kindle+対象 : ${kuCount} 件`);
    console.log("次のコマンドで一覧 HTML / CSV に反映できます（既存キャッシュに自動マージ）:");
    console.log("  python lister.py --open");
    console.log("========================================");
  }

  main().catch((err) => {
    console.error("[Kindleポイント確認] 予期せぬエラー:", err);
  });
})();
