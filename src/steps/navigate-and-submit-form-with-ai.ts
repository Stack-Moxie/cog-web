import * as crypto from 'crypto';
import { BaseStep, ExpectedRecord, Field, StepInterface } from '../core/base-step';
import { Step, RunStepResponse, FieldDefinition, StepDefinition, RecordDefinition, StepRecord } from '../proto/cog_pb';
import { AiFormCache } from '../client/ai-form-cache';
import { AiFormFill, AiFillAction, AiFormFillDomHelper } from '../client/mixins/ai-form-fill';

export class NavigateAndSubmitFormWithAI extends BaseStep implements StepInterface {

  protected stepName: string = 'Navigate and submit form with AI';
  protected stepExpression: string = 'navigate and fill a form at (?<webPageUrl>.+) using AI';
  protected stepType: StepDefinition.Type = StepDefinition.Type.ACTION;
  protected actionList: string[] = ['navigate'];
  protected targetObject: string = 'Navigate and fill out form with AI';

  protected expectedFields: Field[] = [
    {
      field: 'webPageUrl',
      type: FieldDefinition.Type.URL,
      description: 'Page URL',
    },
    {
      field: 'fieldOverrides',
      type: FieldDefinition.Type.MAP,
      description: 'Optional map of specific field values to enforce (matched by label, name, or placeholder), e.g. Country → U.S.A., State → Georgia',
      optionality: FieldDefinition.Optionality.OPTIONAL,
    },
    {
      field: 'maxAttempts',
      type: FieldDefinition.Type.NUMERIC,
      description: 'Max AI retry attempts on failure (default 2, max 3)',
      optionality: FieldDefinition.Optionality.OPTIONAL,
    },
    {
      field: 'cacheStrategy',
      type: FieldDefinition.Type.STRING,
      description: '"hash" (default — Redis cache, re-runs AI only when form changes) or "promote" (rewrites scenario with concrete steps on first success)',
      optionality: FieldDefinition.Optionality.OPTIONAL,
    },
    {
      field: 'userHint',
      type: FieldDefinition.Type.STRING,
      description: 'Optional additional instructions for the AI about this specific form (e.g. "Click the Contact Us tab first to reveal the form" or "Select Country before the State dropdown appears"). Must relate to form interaction only.',
      optionality: FieldDefinition.Optionality.OPTIONAL,
    },
  ];

  protected expectedRecords: ExpectedRecord[] = [
    {
      id: 'formFill',
      type: RecordDefinition.Type.KEYVALUE,
      fields: [
        { field: 'url', type: FieldDefinition.Type.STRING, description: 'URL navigated to' },
        { field: 'actionsCount', type: FieldDefinition.Type.NUMERIC, description: 'Number of fill actions executed' },
        { field: 'attempts', type: FieldDefinition.Type.NUMERIC, description: 'Number of AI attempts made (0 if served from cache)' },
        { field: 'fromCache', type: FieldDefinition.Type.BOOLEAN, description: 'Whether fill actions were served from the Redis cache' },
        { field: 'cacheStrategy', type: FieldDefinition.Type.STRING, description: 'Cache strategy used' },
      ],
      dynamicFields: true,
    },
  ];

  async executeStep(step: Step): Promise<RunStepResponse> {
    const stepData: any = step.getData().toJavaScript();
    const url: string = stepData.webPageUrl;
    const maxAttempts: number = Math.min(Math.max(parseInt(stepData.maxAttempts) || 2, 1), 3);
    const stepOrder: number = stepData['__stepOrder'] || 1;

    // Only 'hash' and 'promote' are supported. 'always' was removed to prevent
    // unbounded AI spend; anything else is silently normalised to 'hash'.
    const rawStrategy: string = stepData.cacheStrategy || 'hash';
    const cacheStrategy: string = ['hash', 'promote'].includes(rawStrategy) ? rawStrategy : 'hash';
    if (rawStrategy !== cacheStrategy) {
      console.log(`[AI-Step] Unsupported cacheStrategy "${rawStrategy}" — falling back to "hash"`);
    }

    const fieldOverrides: Record<string, string> = (stepData.fieldOverrides && typeof stepData.fieldOverrides === 'object')
      ? stepData.fieldOverrides
      : {};

    const userHint: string = AiFormFill.sanitizeUserHint(stepData.userHint || '');
    if (stepData.userHint && !userHint) {
      console.log('[AI-Step] userHint was provided but contained disallowed content and was ignored.');
    }

    const requestorId: string = (this.client.idMap && this.client.idMap.requestorId) || 'unknown';

    console.log(`[AI-Step] NavigateAndSubmitFormWithAI — url=${url} strategy=${cacheStrategy} maxAttempts=${maxAttempts} requestorId=${requestorId}${userHint ? ' (userHint provided)' : ''}`);

    // Create the DOM helper — holds all Puppeteer interaction logic.
    const domHelper = new AiFormFillDomHelper(this.client);

    // ── Step 1: Navigate ─────────────────────────────────────────────────────
    console.time('time');
    try {
      await this.client.navigateToUrl(
        url,
        stepData.throttle || false,
        stepData.maxInflightRequests || 0,
      );
    } catch (navErr) {
      console.log(`[AI-Step] Navigation failed — ${url}: ${navErr.toString()}`);
      const screenshot = await domHelper.safeCapture();
      return this.error(
        'Failed to navigate to %s: %s',
        [url, navErr.toString()],
        screenshot ? [this.binary('screenshot', 'Screenshot', 'image/jpeg', screenshot)] : [],
      );
    }

    // ── Step 2a: Dismiss cookie/consent banners ───────────────────────────────
    await domHelper.dismissCookieBanners();

    // ── Step 2b: Scroll to 75% to trigger intersection-observer lazy loading ──
    try {
      await this.client.scrollTo(75, '%');
      await domHelper.sleep(2000);
    } catch (_) {}
    let preRevealHtml = '';
    let preRevealScreenshot = '';
    if (userHint) {
      try {
        preRevealHtml = await domHelper.captureFullPageHtml();
      } catch (_) {}
      preRevealScreenshot = await domHelper.safeCaptureBase64();
      console.log(`[AI-Step] preRevealHtml length=${preRevealHtml.length} iframes=${(preRevealHtml.match(/<iframe/gi) || []).length} (first 800 chars): ${preRevealHtml.substring(0, 800)}`);
    }
    try {
      await this.client.scrollTo(0, '%');
      await domHelper.sleep(500);
    } catch (_) {}

    // ── Step 3: Configure AI ─────────────────────────────────────────────────
    let aiHelper: AiFormFill | null = null;
    try {
      aiHelper = new AiFormFill();
    } catch (configErr) {
      console.log(`[AI-Step] Azure OpenAI not configured: ${configErr.toString()}`);
      const screenshot = await domHelper.safeCapture();
      return this.error(
        'Azure OpenAI is not configured: %s',
        [configErr.toString()],
        screenshot ? [this.binary('screenshot', 'Screenshot', 'image/jpeg', screenshot)] : [],
      );
    }

    // ── Step 4: Fetch cache entry early (for reveal actions) ─────────────────
    const cache = new AiFormCache(this.client.redisClient);
    const cacheEntry = cacheStrategy === 'hash' ? await cache.get(requestorId, url) : null;

    // ── Step 5: Revelation phase (hint-triggered) ─────────────────────────────
    let revealActions: AiFillAction[] = [];
    if (userHint) {
      if (cacheEntry?.revealActions && cacheEntry.revealActions.length > 0) {
        revealActions = cacheEntry.revealActions as AiFillAction[];
        console.log(`[AI-Step] Using ${revealActions.length} cached reveal action(s) for ${url}`);
        await domHelper.executeFillActions(revealActions, true);
        const maxWait = Math.max(2000, ...revealActions.map(a => a.waitAfter || 0));
        await domHelper.sleep(maxWait);
      } else {
        const MAX_REVEAL_ROUNDS = 2;
        for (let round = 0; round < MAX_REVEAL_ROUNDS; round++) {
          let revealPageHtml: string;
          let revealScreenshot: string;
          if (round === 0) {
            revealPageHtml = preRevealHtml;
            revealScreenshot = preRevealScreenshot;
          } else {
            revealPageHtml = '';
            try { revealPageHtml = await domHelper.captureFullPageHtml(); } catch (_) {}
            revealScreenshot = await domHelper.safeCaptureBase64();
          }

          console.log(`[AI-Step] Calling reveal AI (round ${round + 1}/${MAX_REVEAL_ROUNDS}) for ${url}`);

          let roundActions: AiFillAction[] = [];
          try {
            roundActions = await aiHelper.getRevealActions(revealScreenshot, revealPageHtml, userHint);
          } catch (revealErr) {
            console.log(`[AI-Step] Reveal AI round ${round + 1} failed (non-fatal): ${revealErr.toString()}`);
            break;
          }

          if (roundActions.length === 0) {
            console.log(`[AI-Step] Reveal AI returned no actions (round ${round + 1}) — form appears visible`);
            break;
          }

          revealActions.push(...roundActions);

          console.log(`[AI-Step] Executing ${roundActions.length} reveal action(s) (round ${round + 1})`);
          const anyRevealFailed = await domHelper.executeFillActions(roundActions, true);
          const maxWait = Math.max(2000, ...roundActions.map(a => a.waitAfter || 0));
          await domHelper.sleep(maxWait);

          if (!anyRevealFailed) break;
        }
      }
    }

    // ── Step 5b: Reset active frame to main page ──────────────────────────────
    // Revelation's focusFrame action may have shifted Puppeteer's ___currentFrame
    // to an iframe (e.g. the AI guessed the form lives in an iframe when it doesn't).
    // Always reset to the main frame before the fill phase. If the form actually IS
    // in an iframe the AI's fill actions will include their own focusFrame first.
    try { await this.client.focusFrame('main'); } catch (_) {}

    // ── Step 6: Extract rendered form HTML + structural fingerprint ───────────
    let formHtml = '';
    try {
      formHtml = await this.client.client.evaluate(() => {
        function stripStyles(el: Element): Element {
          const clone = el.cloneNode(true) as Element;
          clone.querySelectorAll('style').forEach(s => s.remove());
          return clone;
        }

        function insideForm(el: Element): boolean {
          let p: Element | null = el.parentElement;
          while (p) {
            if (p.tagName === 'FORM') return true;
            p = p.parentElement;
          }
          return false;
        }

        const parts: string[] = [];

        Array.from(document.querySelectorAll('select'))
          .filter(sel => !insideForm(sel))
          .forEach(sel => {
            let container: Element = sel;
            for (let i = 0; i < 3; i++) {
              if (!container.parentElement || container.parentElement === document.body) break;
              container = container.parentElement;
            }
            parts.push(stripStyles(container).outerHTML);
          });

        Array.from(document.querySelectorAll('form'))
          .forEach(f => parts.push(stripStyles(f).outerHTML));

        return parts.length > 0 ? parts.join('\n') : document.body.innerHTML;
      }) as string;
      console.log(`[AI-Step] formHtml length=${formHtml.length} (first 400 chars): ${formHtml.substring(0, 400)}`);
    } catch (htmlErr) {
      console.log(`[AI-Step] HTML extraction failed (non-fatal) — ${htmlErr.toString()}`);
    }

    let formStructure = '';
    try {
      formStructure = await this.client.client.evaluate(() => {
        const fields: object[] = [];
        document.querySelectorAll('form input, form select, form textarea, form button[type="submit"]').forEach((el) => {
          const entry: any = {
            tag: el.tagName.toLowerCase(),
            name: (el as HTMLInputElement).name || '',
            id: el.id || '',
            type: (el as HTMLInputElement).type || '',
          };
          if (el.tagName === 'SELECT') {
            entry.options = Array.from((el as HTMLSelectElement).options)
              .map((o) => o.value)
              .filter(Boolean)
              .sort();
          }
          if (entry.tag === 'input' && entry.type === 'hidden') return;
          fields.push(entry);
        });
        return JSON.stringify(fields);
      }) as string;
    } catch (_) {
      formStructure = formHtml;
    }

    const formHash = crypto.createHash('sha256').update(formStructure).digest('hex');

    // ── Step 7: Redis cache check (hash strategy) ─────────────────────────────
    // TEMPORARILY DISABLED — cache fill actions are not applying correctly to the
    // visible form (ghost-form selector issue under investigation). Always fall
    // through to the AI until the cache logic is fixed and re-enabled.
    console.log(`[AI-Step] Cache disabled (temporary) — calling AI for ${url}`);

    // ── Step 8: AI fill loop ──────────────────────────────────────────────────
    const initialScreenshot = await domHelper.safeCaptureBase64();
    const preSubmitUrl = await domHelper.safeGetUrl();

    let messages: any[] = [];
    let fillActions: AiFillAction[] | null = null;
    let lastError = '';
    let lastScreenshot: any = null;
    let schedulingRequired = false;

    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      try {
        if (attempt > 1) {
          const earlyOutcome = await domHelper.detectSuccess(preSubmitUrl, (fillActions || []).map(a => a.selector));
          if (earlyOutcome === 'success') {
            console.log(`[AI-Step] Late success detected after attempt ${attempt - 1} for ${url}`);
            lastScreenshot = await domHelper.safeCapture();
            const records = this.buildRecords(url, fillActions!.length, attempt - 1, false, cacheStrategy, revealActions, fillActions!, lastScreenshot, stepOrder);
            // cache.set temporarily disabled — see Step 7 comment above
            return this.pass(
              'Successfully filled out and submitted the form at %s after %d AI attempt(s)',
              [url, attempt - 1],
              records,
            );
          }
          if (earlyOutcome === 'scheduling_required') {
            console.log(`[AI-Step] Scheduling follow-up detected on retry check — handling...`);
            schedulingRequired = true;
            break;
          }
          const retryScreenshot = await domHelper.safeCaptureBase64();
          messages.push(aiHelper.buildRetryMessage(retryScreenshot, lastError));
        }

        console.log(`[AI-Step] Calling AI — attempt ${attempt}/${maxAttempts} for ${url}`);
        try {
          const result = await aiHelper.getFillActions(initialScreenshot, formHtml, fieldOverrides, messages, userHint);
          messages = result.messages;
          fillActions = result.actions;
        } catch (aiErr) {
          if (fillActions && fillActions.length > 0) {
            console.log(`[AI-Step] AI call failed on attempt ${attempt} (${aiErr}) — reusing ${fillActions.length} action(s) from previous attempt`);
          } else {
            throw aiErr;
          }
        }

        const submitClickActions = fillActions.filter(a => a.inputType === 'click');
        const fieldFillActions = fillActions.filter(a => a.inputType !== 'click');

        // Resolve the submit form scope once from the click action's button so that
        // executeFillActions and fillProgressiveFields can scope all field fills to
        // the correct form (e.g. the Unbounce form rather than the off-screen ghost).
        let submitFormScope: string | null = null;
        if (submitClickActions.length > 0) {
          try {
            submitFormScope = await domHelper.resolveSubmitFormScope(submitClickActions[0].selector);
          } catch (_) {}
        }

        const anyFillFailed = await domHelper.executeFillActions(fieldFillActions, false, fieldOverrides, submitFormScope);

        // Note: applyOverridesToPage (the DOM-scan safety-net) is intentionally
        // not called here. Overrides are applied inline by executeFillActions using
        // the AI's already-resolved selectors, which is more reliable than
        // re-querying all forms by key name (which can match the wrong field).
        // The safety-net is kept on AiFormFillDomHelper for use in edge cases.

        await domHelper.fillProgressiveFields(aiHelper, messages, fieldOverrides, url, submitFormScope);

        if (anyFillFailed) {
          console.log(`[AI-Step] One or more fill actions failed on attempt ${attempt} — progressive scan ran to compensate`);
        }

        await domHelper.fillEmptyRequiredSelects(fieldOverrides);
        await domHelper.fillEmptyRequiredInputs(fieldOverrides);

        await domHelper.executeFillActions(submitClickActions);
        await domHelper.sleep(1500);

        // First quick check — catches URL redirects and instant success messages.
        let outcome = await domHelper.detectSuccess(preSubmitUrl, fieldFillActions.map(a => a.selector));

        // Scheduling UIs (LeanData, Calendly, etc.) can take 2–5s to render
        // after the form is submitted. If the first check found nothing, wait
        // an additional 3s before concluding this attempt failed.
        if (outcome === 'none') {
          await domHelper.sleep(3000);
          outcome = await domHelper.detectSuccess(preSubmitUrl, fieldFillActions.map(a => a.selector));
        }

        if (outcome === 'success') {
          // cache.set temporarily disabled — see Step 7 comment above
          lastScreenshot = await domHelper.safeCapture();
          const records = this.buildRecords(url, fillActions.length, attempt, false, cacheStrategy, revealActions, fillActions, lastScreenshot, stepOrder);
          console.log(`[AI-Step] Form submitted successfully on attempt ${attempt} for ${url}`);
          return this.pass(
            'Successfully filled out and submitted the form at %s after %d AI attempt(s)',
            [url, attempt],
            records,
          );
        }

        if (outcome === 'scheduling_required') {
          console.log(`[AI-Step] Scheduling follow-up detected after attempt ${attempt} — handling...`);
          schedulingRequired = true;
          break;
        }

        lastError = await domHelper.extractErrorText();
        console.log(`[AI-Step] Attempt ${attempt} did not detect submission — page errors: "${lastError || '(none)'}"`);
        lastScreenshot = await domHelper.safeCapture();

      } catch (attemptErr) {
        lastError = attemptErr.toString();
        lastScreenshot = await domHelper.safeCapture();
        console.log(`[AI-Step] Attempt ${attempt} error: ${lastError}`);
      }
    }

    // ── Step 9: Scheduling follow-up ─────────────────────────────────────────
    if (schedulingRequired) {
      console.log(`[AI-Step] Handling scheduling follow-up for ${url}`);
      const schedulingResult = await domHelper.handleSchedulingFollowup(2, fieldOverrides);
      lastScreenshot = await domHelper.safeCapture();

      const records = this.buildRecords(
        url,
        fillActions ? fillActions.length : 0,
        maxAttempts,
        false,
        cacheStrategy,
        revealActions,
        fillActions || [],
        lastScreenshot,
        stepOrder,
      );

      if (schedulingResult.success) {
        return this.pass(
          'Successfully filled out and submitted the form at %s, and scheduled a%s meeting',
          [url, schedulingResult.slotText ? ` ${schedulingResult.slotText}` : ''],
          records,
        );
      }

      return this.fail(
        'Form at %s was submitted but scheduling follow-up failed: %s',
        [url, schedulingResult.errorMessage || 'unknown error'],
        records,
      );
    }

    // ── All attempts exhausted ────────────────────────────────────────────────
    console.log(`[AI-Step] All ${maxAttempts} attempt(s) exhausted for ${url}`);

    const errorRecords: StepRecord[] = [];
    if (lastScreenshot) {
      errorRecords.push(this.binary('screenshot', 'Final Screenshot', 'image/jpeg', lastScreenshot));
    }
    errorRecords.push(this.keyValue('formFill', 'Form Fill Failed', {
      url,
      actionsCount: fillActions ? fillActions.length : 0,
      attempts: maxAttempts,
      fromCache: false,
      cacheStrategy,
      lastError,
    }));

    return this.error(
      'Failed to fill and submit the form at %s after %d attempt(s). Last error: %s',
      [url, maxAttempts, lastError],
      errorRecords,
    );
  }

  // ── Record builders ───────────────────────────────────────────────────────

  private buildRecords(
    url: string,
    actionsCount: number,
    attempts: number,
    fromCache: boolean,
    cacheStrategy: string,
    revealActions: AiFillAction[],
    fillActions: AiFillAction[],
    screenshot: any,
    stepOrder: number,
  ): StepRecord[] {
    const records: StepRecord[] = [];

    if (screenshot) {
      records.push(this.binary('screenshot', 'Screenshot', 'image/jpeg', screenshot));
    }

    const summaryData = { url, actionsCount, attempts, fromCache, cacheStrategy };
    records.push(this.keyValue('formFill', 'Form Fill Summary', summaryData));
    records.push(this.keyValue(`formFill.${stepOrder}`, `Form Fill Summary from Step ${stepOrder}`, summaryData));

    if (cacheStrategy === 'promote' && fillActions.length > 0) {
      const promotedSteps = this.buildPromotedSteps(url, revealActions, fillActions);
      records.push(this.keyValue('exposeOnPass:promotedSteps', 'Promoted Concrete Steps', {
        stepsJson: JSON.stringify(promotedSteps),
      }));
    }

    return records;
  }

  /**
   * Builds the concrete step definitions that replace this AI step when
   * cacheStrategy === "promote". Revelation steps (click/select/scroll/focusFrame)
   * are prepended before the fill steps so the promoted scenario is fully
   * self-contained.
   */
  private buildPromotedSteps(url: string, revealActions: AiFillAction[], fillActions: AiFillAction[]): any[] {
    const steps: any[] = [
      {
        stepId: 'NavigateToPage',
        name: 'Navigate to a webpage',
        cog: 'automatoninc/web',
        data: { webPageUrl: url },
      },
    ];

    let pendingWaitFor: number | undefined;

    const buildStep = (stepObj: any): any => {
      if (pendingWaitFor) {
        stepObj.waitFor = pendingWaitFor;
        pendingWaitFor = undefined;
      }
      return stepObj;
    };

    for (const action of revealActions) {
      if (action.inputType === 'focusFrame') {
        steps.push(buildStep({
          stepId: 'FocusOnFrame',
          name: 'Focus on frame',
          cog: 'automatoninc/web',
          data: { domQuerySelector: action.selector },
        }));
      } else if (action.inputType === 'click') {
        steps.push(buildStep({
          stepId: 'ClickOnElement',
          name: 'Click an element on a page',
          cog: 'automatoninc/web',
          data: { domQuerySelector: action.selector },
        }));
      } else if (action.inputType === 'selectCustomDropdown') {
        steps.push(buildStep({
          stepId: 'ClickOnElement',
          name: 'Click an element on a page',
          cog: 'automatoninc/web',
          data: { domQuerySelector: action.selector },
        }));
      } else if (action.inputType === 'select') {
        steps.push(buildStep({
          stepId: 'EnterValueIntoField',
          name: 'Fill out a form field',
          cog: 'automatoninc/web',
          data: { domQuerySelector: action.selector, value: action.value },
        }));
      } else if (action.inputType === 'scroll') {
        steps.push(buildStep({
          stepId: 'ScrollTo',
          name: 'Scroll on a web page',
          cog: 'automatoninc/web',
          data: { depth: 75, units: '%' },
        }));
      }

      if (action.waitAfter) {
        pendingWaitFor = Math.ceil(action.waitAfter / 1000);
      }
    }

    for (const action of fillActions) {
      if (action.inputType === 'click') {
        steps.push(buildStep({
          stepId: 'SubmitFormByClickingButton',
          name: 'Submit a form by clicking a button',
          cog: 'automatoninc/web',
          data: { domQuerySelector: action.selector },
        }));
      } else if (action.inputType === 'focusFrame') {
        steps.push(buildStep({
          stepId: 'FocusOnFrame',
          name: 'Focus on frame',
          cog: 'automatoninc/web',
          data: { domQuerySelector: action.selector },
        }));
      } else if (action.inputType === 'selectCustomDropdown') {
        steps.push(buildStep({
          stepId: 'ClickOnElement',
          name: 'Click an element on a page',
          cog: 'automatoninc/web',
          data: { domQuerySelector: action.selector },
        }));
      } else {
        steps.push(buildStep({
          stepId: 'EnterValueIntoField',
          name: 'Fill out a form field',
          cog: 'automatoninc/web',
          data: { domQuerySelector: action.selector, value: action.value },
        }));
      }
    }

    return steps;
  }
}

export { NavigateAndSubmitFormWithAI as Step };
