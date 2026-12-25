const PROPS = PropertiesService.getScriptProperties();

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({
    status: 'online',
    message: 'AI Collab Hub GAS Backend (AUTO Mode) is running.',
    time: new Date().toISOString()
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let payload;
  try {
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse({ status: 'error', error: 'Invalid JSON payload' });
  }

  const project = payload.project || 'TW-REMS';
  const target = (payload.target || 'AUTO').toUpperCase();
  const message = (payload.message || '').trim();
  const action = payload.action || 'chat';

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName('ChatLog') || ss.getSheets()[0];

  if (action === 'history') {
    return jsonResponse({ status: 'success', history: getRecentHistory(logSheet, project, 20) });
  }

  if (!message) {
    return jsonResponse({ status: 'error', error: '메시지가 비어 있습니다.' });
  }

  logSheet.appendRow([new Date(), project, 'USER', message, 'OK', target]);

  const contextText = getRecentHistory(logSheet, project, 6)
    .map(r => `[${r.sender}]: ${r.text}`)
    .join('\n');

  const results = {};
  const errors = {};

  try {
    // ⚡ 원클릭 자동 파이프라인: 설계 -> 검토 -> GitHub 즉시 커밋
    if (target === 'AUTO') {
      // 1단계: Gemini 설계
      try {
        results.GEMINI = callGemini(contextText, `[1단계: 아키텍처 및 상세 설계]\n${message}`);
        logSheet.appendRow([new Date(), project, 'GEMINI', results.GEMINI, 'OK', 'AUTO_1_DESIGN']);
      } catch (err) {
        errors.GEMINI = err.message;
        logSheet.appendRow([new Date(), project, 'GEMINI', err.message, 'ERROR', 'AUTO_1_FAIL']);
      }

      // 2단계: 검토 (OpenAI 키가 있으면 ChatGPT, 없으면 Gemini가 검토자 모드로 자동 수행)
      if (results.GEMINI) {
        const reviewPrompt = `아래 설계안의 예외 케이스, 버그 가능성, 보안/성능 허점을 짧고 날카롭게 3~5가지로 검토하세요.\n\n[요청]: ${message}\n[설계안]: ${results.GEMINI}`;
        try {
          if (PROPS.getProperty('OPENAI_API_KEY')) {
            results.CHATGPT = callOpenAI(contextText, reviewPrompt);
            logSheet.appendRow([new Date(), project, 'CHATGPT', results.CHATGPT, 'OK', 'AUTO_2_REVIEW']);
          } else {
            results.REVIEW = callGemini(contextText, reviewPrompt, '당신은 깐깐한 시니어 코드 리뷰어입니다. 설계의 허점과 예외 처리만 짧고 명확하게 지적하세요.');
            logSheet.appendRow([new Date(), project, 'REVIEW', results.REVIEW, 'OK', 'AUTO_2_REVIEW']);
          }
        } catch (err) {
          errors.REVIEW = err.message;
        }
      }

      // 3단계: GitHub COLLAB_TASK.md 자동 커밋
      if (results.GEMINI) {
        const combinedContext = [
          `### 1. 설계안 (GEMINI)\n${results.GEMINI}`,
          results.CHATGPT ? `### 2. 검토 의견 (CHATGPT)\n${results.CHATGPT}` : '',
          results.REVIEW ? `### 2. 자동 검토 의견 (REVIEW)\n${results.REVIEW}` : ''
        ].filter(Boolean).join('\n\n');

        try {
          results.ANTIGRAVITY = pushToGitHubTask(project, combinedContext, message);
          logSheet.appendRow([new Date(), project, 'ANTIGRAVITY', results.ANTIGRAVITY, 'PUSHED', 'AUTO_3_GITHUB']);
        } catch (err) {
          errors.ANTIGRAVITY = err.message;
          logSheet.appendRow([new Date(), project, 'ANTIGRAVITY', err.message, 'ERROR', 'AUTO_3_FAIL']);
        }
      }
    }

    // 개별 / 전체 릴레이 호출
    if (target === 'GEMINI' || target === 'ALL') {
      try {
        results.GEMINI = callGemini(contextText, message);
        logSheet.appendRow([new Date(), project, 'GEMINI', results.GEMINI, 'OK', '']);
      } catch (err) {
        errors.GEMINI = err.message;
        logSheet.appendRow([new Date(), project, 'GEMINI', err.message, 'ERROR', 'Retry']);
      }
    }

    if (target === 'CHATGPT' || target === 'ALL') {
      try {
        const ctx = results.GEMINI ? `${contextText}\n[GEMINI 설계안]: ${results.GEMINI}` : contextText;
        results.CHATGPT = callOpenAI(ctx, message);
        logSheet.appendRow([new Date(), project, 'CHATGPT', results.CHATGPT, 'OK', '']);
      } catch (err) {
        errors.CHATGPT = err.message;
        logSheet.appendRow([new Date(), project, 'CHATGPT', err.message, 'ERROR', 'Retry']);
      }
    }

    if (target === 'CLAUDE' || target === 'ALL') {
      try {
        const ctxParts = [contextText];
        if (results.GEMINI) ctxParts.push(`[GEMINI 설계안]: ${results.GEMINI}`);
        if (results.CHATGPT) ctxParts.push(`[CHATGPT 검토]: ${results.CHATGPT}`);
        results.CLAUDE = callClaude(ctxParts.join('\n'), message);
        logSheet.appendRow([new Date(), project, 'CLAUDE', results.CLAUDE, 'OK', '']);
      } catch (err) {
        errors.CLAUDE = err.message;
        logSheet.appendRow([new Date(), project, 'CLAUDE', err.message, 'ERROR', 'Retry']);
      }
    }

    if (target === 'MUSE') {
      results.MUSE = `[Muse 연동 대기] 아래 요청을 아이디어/문서화 관점으로 정리했습니다:\n\n${message}`;
      logSheet.appendRow([new Date(), project, 'MUSE', results.MUSE, 'STUB', 'Manual/Webhook']);
    }

    if (target === 'ANTIGRAVITY') {
      try {
        results.ANTIGRAVITY = pushToGitHubTask(project, contextText, message);
        logSheet.appendRow([new Date(), project, 'ANTIGRAVITY', results.ANTIGRAVITY, 'PUSHED', 'Check GitHub']);
      } catch (err) {
        errors.ANTIGRAVITY = err.message;
        logSheet.appendRow([new Date(), project, 'ANTIGRAVITY', err.message, 'ERROR', 'Check Token/Repo']);
      }
    }
  } catch (globalErr) {
    errors.GLOBAL = globalErr.message;
  }

  return jsonResponse({ status: 'success', project, target, results, errors });
}

function callGemini(context, userMsg, customRole) {
  const apiKey = PROPS.getProperty('GEMINI_API_KEY');
  if (!apiKey) throw new Error('GEMINI_API_KEY가 스크립트 속성에 없습니다.');

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${apiKey}`;
  const systemPrompt = customRole || '당신은 총괄 기획자 겸 아키텍트입니다. 핵심을 간결하고 구조적으로 설계하세요.';
  const fullPrompt = `${systemPrompt}\n\n[이전 대화]\n${context}\n\n[현재 요청]\n${userMsg}`;

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      contents: [{ parts: [{ text: fullPrompt }] }]
    }),
    muteHttpExceptions: true
  });

  const json = JSON.parse(res.getContentText());
  if (res.getResponseCode() !== 200) {
    throw new Error(`Gemini 오류(${res.getResponseCode()}): ${json.error?.message || res.getContentText()}`);
  }
  return json.candidates[0].content.parts[0].text;
}

function callOpenAI(context, userMsg) {
  const apiKey = PROPS.getProperty('OPENAI_API_KEY');
  if (!apiKey) throw new Error('OPENAI_API_KEY가 스크립트 속성에 없습니다.');

  const res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: `Bearer ${apiKey}` },
    payload: JSON.stringify({
      model: 'gpt-4o-mini',
      messages: [
        { role: 'system', content: '당신은 검증/리뷰어입니다. 예외 케이스, 보안/성능 허점, 개선 포인트를 날카롭고 짧게 지적하세요.' },
        { role: 'user', content: `[이전 대화]\n${context}\n\n[현재 요청]\n${userMsg}` }
      ]
    }),
    muteHttpExceptions: true
  });

  const json = JSON.parse(res.getContentText());
  if (res.getResponseCode() !== 200) {
    throw new Error(`OpenAI 오류(${res.getResponseCode()}): ${json.error?.message || res.getContentText()}`);
  }
  return json.choices[0].message.content;
}

function callClaude(context, userMsg) {
  const apiKey = PROPS.getProperty('CLAUDE_API_KEY');
  if (!apiKey) throw new Error('CLAUDE_API_KEY가 스크립트 속성에 없습니다.');

  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01'
    },
    payload: JSON.stringify({
      model: 'claude-3-5-sonnet-latest',
      max_tokens: 2048,
      system: '당신은 시니어 개발자입니다. 바로 복붙해 쓸 수 있는 깔끔한 코드와 구현 핵심만 제시하세요.',
      messages: [
        { role: 'user', content: `[이전 대화]\n${context}\n\n[현재 요청]\n${userMsg}` }
      ]
    }),
    muteHttpExceptions: true
  });

  const json = JSON.parse(res.getContentText());
  if (res.getResponseCode() !== 200) {
    throw new Error(`Claude 오류(${res.getResponseCode()}): ${json.error?.message || res.getContentText()}`);
  }
  return json.content[0].text;
}

function pushToGitHubTask(project, context, instruction) {
  const token = PROPS.getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('GITHUB_TOKEN이 스크립트 속성에 없습니다.');

  const repoMap = {
    'TW-REMS': 'evan0481-lgtm/tw-rems-server',
    'HOMEPAGE': 'evan0481-lgtm/twens-redesign'
  };
  const repo = repoMap[project] || 'evan0481-lgtm/tw-rems-server';
  const path = 'COLLAB_TASK.md';
  const url = `https://api.github.com/repos/${repo}/contents/${path}`;

  const content = [
    `# [${project}] AI 협업 자동 작업 지시서`,
    `- 생성 시각: ${new Date().toISOString()}`,
    ``,
    `## 최신 실행 지시`,
    instruction,
    ``,
    `## AI 설계 및 검토 결과`,
    context
  ].join('\n');

  const body = {
    message: `chore: auto-update COLLAB_TASK from AI Hub (${project})`,
    content: Utilities.base64Encode(content, Utilities.Charset.UTF_8)
  };

  const getRes = UrlFetchApp.fetch(url, {
    headers: { Authorization: `token ${token}`, 'User-Agent': 'AI-Collab-Hub' },
    muteHttpExceptions: true
  });
  if (get