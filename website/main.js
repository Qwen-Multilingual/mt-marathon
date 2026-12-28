const menu = document.querySelector('#menu');
menu.hidden = false;
menu.addEventListener('click', () => {
  menu.setAttribute('aria-expanded', menu.getAttribute('aria-expanded') !== 'true');
});
document.addEventListener('click', event => {
  if (!menu.contains(event.target)) menu.setAttribute('aria-expanded', 'false');
});
document.addEventListener('keydown', event => {
  if (event.key === 'Escape' && menu.getAttribute('aria-expanded') === 'true') {
    menu.setAttribute('aria-expanded', 'false');
    menu.focus();
  }
});

const copy = document.querySelector('#copy');
copy.hidden = !navigator.clipboard;
copy.addEventListener('click', async () => {
  const commands = document.querySelector('#quickstart code');
  const label = copy.querySelector('span');
  try {
    await navigator.clipboard.writeText(commands.textContent);
    label.textContent = 'Copied';
  } catch {
    window.getSelection().selectAllChildren(commands);
    label.textContent = 'Copy selected text';
  }
  setTimeout(() => { label.textContent = 'Copy'; }, 2200);
});

const view = document.querySelector('#view');
const group = document.querySelector('#group');
const groups = Array.from(group.options, option => option.value).slice(1);
const table = document.querySelector('#scores');
const sortButtons = table.querySelectorAll('button[data-metric]');
const metrics = ['tpr', 'dpr', 'rpr'];
const statusLine = document.querySelector('#score-status');

function parseResults(csv) {
  const [header, ...lines] = csv.trim().split(/\r?\n/);
  const columns = header.split(',');
  if (!lines.length) throw new Error('Empty results');

  return lines.map(line => {
    const cells = line.split(',');
    const row = Object.fromEntries(columns.map((column, index) => [column, cells[index]]));
    if (!row.model || !groups.includes(row.group) || cells.length !== columns.length) {
      throw new Error('Invalid model row');
    }
    for (const option of view.options) {
      for (const metric of metrics) {
        const key = `${option.value}_${metric}_pct`;
        const score = Number(row[key]);
        if (!row[key]?.trim() || !Number.isFinite(score) || score < 0 || score > 100) {
          throw new Error(`Invalid percentage in ${key}`);
        }
        row[key] = score;
      }
    }
    return row;
  });
}

function scoresFor(models, scope) {
  return models.map(row => ({
    model: row.model,
    group: row.group,
    tpr: row[`${scope}_tpr_pct`],
    dpr: row[`${scope}_dpr_pct`],
    rpr: row[`${scope}_rpr_pct`],
  }));
}

function byTask(left, right) {
  return right.tpr - left.tpr || right.dpr - left.dpr || right.rpr - left.rpr;
}

function showLeader(models) {
  const leader = scoresFor(models, 'overall').sort(byTask)[0];
  document.querySelector('.leader h2').textContent = leader.model;
  for (const item of document.querySelectorAll('[data-rate]')) {
    const value = leader[item.dataset.rate].toFixed(1);
    item.querySelector('span').textContent = value;
    item.style.setProperty('--rate', `${value}%`);
  }
}

function addHeading(row, label, scope) {
  const heading = document.createElement('th');
  heading.scope = scope;
  heading.textContent = label;
  row.append(heading);
  return heading;
}

function showScores(models) {
  let sortKey = 'tpr';
  let descending = true;

  function render() {
    const visible = scoresFor(models, view.value).filter(row => group.value === 'all' || row.group === group.value);
    const maxima = Object.fromEntries(metrics.map(key => [key, Math.max(...visible.map(row => row[key]))]));
    visible.sort((left, right) => (descending ? -1 : 1) * (left[sortKey] - right[sortKey]) || byTask(left, right));

    for (const button of sortButtons) {
      if (button.dataset.metric === sortKey) {
        button.parentElement.setAttribute('aria-sort', descending ? 'descending' : 'ascending');
      } else {
        button.parentElement.removeAttribute('aria-sort');
      }
    }

    for (const body of Array.from(table.tBodies)) body.remove();
    for (const name of groups) {
      const rows = visible.filter(row => row.group === name);
      if (!rows.length) continue;
      const body = table.createTBody();
      addHeading(body.insertRow(), name, 'rowgroup').colSpan = metrics.length + 1;
      for (const model of rows) {
        const row = body.insertRow();
        addHeading(row, model.model, 'row');
        for (const key of metrics) {
          const cell = document.createElement('div');
          cell.className = 'cell';
          const best = model[key] > 0 && model[key] === maxima[key];
          const number = document.createElement(best ? 'strong' : 'span');
          number.textContent = `${model[key].toFixed(1)}%`;
          cell.style.setProperty('--rate', number.textContent);
          cell.append(number);
          row.insertCell().append(cell);
        }
      }
    }
    const trials = view.value === 'overall' ? 120 : 30;
    document.querySelector('#result-count').textContent = `${visible.length} models · ${trials} trials per model`;
  }

  for (const button of sortButtons) {
    button.addEventListener('click', () => {
      descending = button.dataset.metric === sortKey ? !descending : true;
      sortKey = button.dataset.metric;
      render();
    });
  }
  view.addEventListener('change', render);
  group.addEventListener('change', render);
  render();
}

async function loadResults() {
  statusLine.textContent = 'Loading results…';
  try {
    const response = await fetch(document.querySelector('#results-csv').href);
    if (!response.ok) throw new Error('Results unavailable');
    const models = parseResults(await response.text());
    showLeader(models);
    showScores(models);
    statusLine.hidden = true;
    document.querySelector('#board').hidden = false;
  } catch {
    statusLine.textContent = 'Interactive results are unavailable. Open the static table or download the CSV.';
  }
}

loadResults();
