// Checks that threat hunter status polls keep going when one poll times out.
// Run: node tests/HunterJobPoll.test.js
const fs = require('fs');
const path = require('path');
const src = fs.readFileSync(path.join(__dirname, '..', 'web-runner', 'www', 'hunter.js'), 'utf8');

function grab(name) {
  let start = src.indexOf(`function ${name}(`);
  if (start >= 6 && src.slice(start - 6, start) === 'async ') start -= 6;
  if (start < 0) throw new Error(`missing ${name}`);
  let i = src.indexOf('{', start);
  let depth = 0;
  for (; i < src.length; i++) {
    if (src[i] === '{') depth++;
    else if (src[i] === '}') {
      depth--;
      if (depth === 0) break;
    }
  }
  return src.slice(start, i + 1);
}

function makePoll(apiImpl) {
  const code = ['isTransientPollError', 'pollJobStatus'].map(grab).join('\n');
  return new Function('api', `${code}\nreturn pollJobStatus;`)(apiImpl);
}

let fails = 0;
function check(name, ok) {
  if (!ok) fails++;
  console.log(`${ok ? 'PASS' : 'FAIL'} ${name}`);
}

(async () => {
  let poll = makePoll(async () => { throw new Error('Request timed out after 20s: /api/triage/bec-review-job?id=abc'); });
  let r = await poll('/api/triage/bec-review-job?id=abc');
  check('poll timeout is transient', r.ok === false);

  poll = makePoll(async () => { throw new TypeError('Failed to fetch'); });
  r = await poll('/x');
  check('network error is transient', r.ok === false);

  poll = makePoll(async () => { throw new Error('Review job was not found.'); });
  let threw = false;
  try { await poll('/x'); } catch (e) { threw = /not found/.test(e.message); }
  check('missing job still fails', threw);

  poll = makePoll(async () => ({ ok: true, job: { done: true } }));
  r = await poll('/x');
  check('successful poll returned', r.ok === true && r.data.job.done === true);

  // Both poll loops use the tolerant helper.
  const pullLoop = grab('waitPlannedPull');
  const reviewFn = grab('requestReview');
  check('planned pull loop tolerates slow polls', pullLoop.includes('pollJobStatus(') && !/await api\(`\/api\/triage\/planned-pull-job/.test(pullLoop));
  check('review loop tolerates slow polls', reviewFn.includes('pollJobStatus(') && !/await api\(`\/api\/triage\/bec-review-job/.test(reviewFn));

  process.exitCode = fails ? 1 : 0;
})();