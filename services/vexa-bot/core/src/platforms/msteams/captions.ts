import { Page } from "playwright";
import { log } from "../../utils";

/**
 * Dismiss the Teams "Want to use your camera and mic for the meeting?" prompt.
 *
 * This is a POST-ADMISSION nag dialog (distinct from the pre-join "Continue
 * without audio or video" dialog handled by dismissTeamsNoMediaConfirmation in
 * join.ts). It renders as a modal overlay (ui-dialog__overlay) that intercepts
 * clicks on the meeting toolbar — notably blocking the "More" button needed to
 * turn on live captions. Because Teams transcription only routes audio to the
 * transcriber while captions are ON (see recording.ts processCaptions), a
 * blocked captions toggle silently kills live transcription even though audio
 * recording (a separate consumer) keeps working.
 *
 * Reported dismiss path: the X (close) button in the dialog's top-right corner.
 * We try several strategies and, whenever the prompt is detected, log the
 * dialog's button inventory + HTML so selectors can be refined from a real run
 * if the close attempt ever misses.
 *
 * Returns true if the prompt was present and is now gone.
 */
export async function dismissTeamsCameraMicPrompt(page: Page, context: string): Promise<boolean> {
  const promptSrc = "use your camera and mic|camera and mic for the meeting|give access to your camera|Always allow";

  const promptVisible = (): Promise<boolean> =>
    page.evaluate((src) => new RegExp(src, "i").test(document.body?.innerText || ""), promptSrc)
      .catch(() => false);

  if (!(await promptVisible())) return false;

  log(`[CameraMicPrompt] Detected camera/mic prompt (${context}) — attempting dismiss`);

  // Diagnostics: capture the dialog's buttons + HTML so we can refine selectors
  // from a real run if the dismiss strategies below miss.
  const diag = await page.evaluate((src) => {
    const pattern = new RegExp(src, "i");
    const dialogs = Array.from(
      document.querySelectorAll('[role="dialog"], .ui-dialog, [class*="dialog" i]')
    ) as HTMLElement[];
    const target = dialogs.find((d) => pattern.test(d.innerText || "")) || null;
    if (!target) return { found: false, buttons: [] as any[], html: "" };
    const buttons = (Array.from(target.querySelectorAll('button, [role="button"]')) as HTMLElement[]).map((el) => {
      const r = el.getBoundingClientRect();
      return {
        text: (el.innerText || "").trim().slice(0, 40),
        aria: el.getAttribute("aria-label") || "",
        tid: el.getAttribute("data-tid") || "",
        x: Math.round(r.left), y: Math.round(r.top), w: Math.round(r.width), h: Math.round(r.height),
      };
    });
    return { found: true, buttons, html: (target.outerHTML || "").slice(0, 1500) };
  }, promptSrc).catch(() => ({ found: false, buttons: [] as any[], html: "" }));

  log(`[CameraMicPrompt] Dialog buttons: ${JSON.stringify(diag.buttons)}`);

  const tryStrategy = async (label: string, fn: () => Promise<void>): Promise<boolean> => {
    try {
      await fn();
      await page.waitForTimeout(600);
      if (!(await promptVisible())) {
        log(`[CameraMicPrompt] ✅ Dismissed (${context}, ${label})`);
        return true;
      }
    } catch (err: any) {
      log(`[CameraMicPrompt] strategy ${label} failed: ${err?.message || err}`);
    }
    return false;
  };

  // Strategy 1: explicit close-button selectors (the top-right X).
  const closeSelectors = [
    // Page-level dismiss button for this exact alert — the X inside the dialog
    // carries no aria/title/tid, so it's unreachable by labeled selectors.
    '[data-tid="callingAlertDismissButton_AudioCapturePermissionDenied"]',
    'button[aria-label="Close" i]',
    'button[aria-label*="close" i]',
    'button[aria-label*="dismiss" i]',
    'button[title="Close" i]',
    '[data-tid="closeButton"]',
    '[role="dialog"] button[aria-label*="close" i]',
  ];
  for (const sel of closeSelectors) {
    const btn = page.locator(sel).first();
    if (await btn.isVisible().catch(() => false)) {
      if (await tryStrategy(`selector=${sel}`, () => btn.click({ timeout: 2500, force: true }))) return true;
    }
  }

  // Strategy 2: click the button nearest the dialog's top-right corner (the X
  // by geometry — robust to missing aria-labels).
  const corner = await page.evaluate((src) => {
    const pattern = new RegExp(src, "i");
    const dialogs = Array.from(
      document.querySelectorAll('[role="dialog"], .ui-dialog, [class*="dialog" i]')
    ) as HTMLElement[];
    const target = dialogs.find((d) => pattern.test(d.innerText || ""));
    if (!target) return null;
    const dr = target.getBoundingClientRect();
    let best: HTMLElement | null = null;
    let bestScore = Infinity;
    for (const el of Array.from(target.querySelectorAll('button, [role="button"]')) as HTMLElement[]) {
      const r = el.getBoundingClientRect();
      if (r.width === 0 || r.height === 0) continue;
      const score = Math.abs(r.right - dr.right) + Math.abs(r.top - dr.top);
      if (score < bestScore) { bestScore = score; best = el; }
    }
    if (!best) return null;
    const r = best.getBoundingClientRect();
    return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
  }, promptSrc).catch(() => null);

  if (corner) {
    if (await tryStrategy("corner-mouse", () => page.mouse.click(corner.x, corner.y))) return true;
  }

  // Strategy 3: Escape key.
  if (await tryStrategy("escape", async () => { await page.keyboard.press("Escape"); })) return true;

  log(`[CameraMicPrompt] ⚠️ Could not dismiss (${context}). Dialog HTML: ${diag.html || "n/a"}`);
  return false;
}

/**
 * Enable Teams live captions for the bot's browser session.
 *
 * Captions are per-user — the bot can always enable them for itself
 * regardless of meeting settings. Once enabled, the caption DOM elements
 * (data-tid="author" + data-tid="closed-caption-text") appear in the page
 * and are observed by the caption MutationObserver in recording.ts.
 *
 * Flow: More → Language and speech → Show live captions
 */
export async function enableTeamsLiveCaptions(page: Page): Promise<void> {
  log("[Captions] Attempting to enable Teams live captions...");

  // Wait for the meeting UI to stabilize
  await page.waitForTimeout(3000);

  // Check if captions are already enabled
  const alreadyEnabled = await page.evaluate(() => {
    return !!document.querySelector('[data-tid="closed-caption-renderer-wrapper"]');
  });

  if (alreadyEnabled) {
    log("[Captions] Live captions already enabled");
    return;
  }

  try {
    // Step 1: Click "More" button in the meeting toolbar.
    // The post-admission camera/mic prompt renders as a modal overlay that
    // intercepts this click (the original cause of silent transcription
    // failure). Dismiss it before — and between — click attempts.
    const moreButton = page.locator(
      '#callingButtons-showMoreBtn, button[aria-label="More"], button[aria-label="More options"]'
    ).first();
    let moreClicked = false;
    for (let attempt = 1; attempt <= 3 && !moreClicked; attempt++) {
      await dismissTeamsCameraMicPrompt(page, `before More click (attempt ${attempt})`);
      try {
        await moreButton.click({ timeout: 5000 });
        moreClicked = true;
      } catch (err: any) {
        log(`[Captions] More click attempt ${attempt}/3 failed: ${err?.message || err}`);
        if (attempt === 3) throw err;
        await page.waitForTimeout(1500);
      }
    }
    log("[Captions] Clicked More menu");
    await page.waitForTimeout(1000);

    // Step 2: Click "Language and speech" — use broad text matching.
    // Log visible menu items for diagnostics.
    const menuItems = await page.evaluate(() => {
      const items = document.querySelectorAll('[role="menuitem"], [role="menuitemcheckbox"], [role="menuitemradio"]');
      return Array.from(items).map(el => ({
        text: (el.textContent || '').trim().substring(0, 60),
        role: el.getAttribute('role') || '',
        visible: (el as HTMLElement).offsetParent !== null
      })).filter(i => i.visible);
    });
    log(`[Captions] Menu items: ${menuItems.map(i => i.text).join(' | ')}`);

    // Step 2: Enable captions.
    // Guest menu has "Captions" directly (no "Language and speech" submenu).
    // Host menu has "Language and speech" → "Show live captions" submenu.
    // Try both paths.
    const enableResult = await page.evaluate(() => {
      const getVisibleItems = () => {
        const items = document.querySelectorAll('[role="menuitem"], [role="menuitemcheckbox"], [role="menuitemradio"]');
        return Array.from(items).filter(el => (el as HTMLElement).offsetParent !== null);
      };

      const items = getVisibleItems();
      const texts = items.map(el => (el.textContent || '').trim().toLowerCase());

      // Path A (guest): Direct "Captions" menu item
      for (const el of items) {
        const text = (el.textContent || '').trim().toLowerCase();
        if (text === 'captions' || text === 'show live captions' || text === 'turn on live captions') {
          (el as HTMLElement).click();
          return { clicked: (el.textContent || '').trim(), path: 'direct' };
        }
      }

      // Path B (host): "Language and speech" submenu
      for (const el of items) {
        const text = (el.textContent || '').toLowerCase();
        if (text.includes('language') && text.includes('speech')) {
          (el as HTMLElement).click();
          return { clicked: (el.textContent || '').trim(), path: 'submenu' };
        }
      }

      return { clicked: null, path: 'none', available: texts.join(' | ') };
    });

    if (!enableResult.clicked) {
      throw new Error(`Could not find captions menu item. Available: ${(enableResult as any).available}`);
    }

    log(`[Captions] Clicked: "${enableResult.clicked}" (${enableResult.path})`);
    await page.waitForTimeout(1000);

    // If we went through submenu path, need to click the actual captions toggle
    if (enableResult.path === 'submenu') {
      const clickedSub = await page.evaluate(() => {
        const items = document.querySelectorAll('[role="menuitem"], [role="menuitemcheckbox"], [role="menuitemradio"]');
        for (const el of items) {
          const text = (el.textContent || '').toLowerCase();
          if (text.includes('live captions') && (el as HTMLElement).offsetParent) {
            (el as HTMLElement).click();
            return (el.textContent || '').trim();
          }
        }
        return null;
      });
      if (clickedSub) {
        log(`[Captions] Clicked submenu: "${clickedSub}"`);
      } else {
        log("[Captions] ⚠️ Could not find live captions in submenu");
      }
      await page.waitForTimeout(1500);
    }

    // Verify captions are now enabled
    const captionsEnabled = await page.evaluate(() => {
      return !!document.querySelector('[data-tid="closed-caption-renderer-wrapper"]');
    });

    if (captionsEnabled) {
      log("[Captions] ✅ Live captions enabled successfully");
    } else {
      log("[Captions] ⚠️ Captions menu clicked but wrapper not found yet — caption observer will detect when it appears");
    }
  } catch (err: any) {
    // Close any open menu before re-throwing
    try {
      await page.keyboard.press('Escape');
    } catch {}
    throw err;
  }
}
