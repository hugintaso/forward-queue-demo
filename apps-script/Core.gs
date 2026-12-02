/** Pure scheduler. Same V8 source is exercised in Node; no ambient clock or Google services. */
var FQ = (function () {
  const MIN = 60000;
  const OPTIONS = [5, 10, 15, 30, 45, 60, 90, 120];
  const PRIORITY = { high: 0, normal: 1, low: 2 };

  function endOfFreeTime(now, horizon, events, requireWindow) {
    if (!Number.isFinite(now) || !Number.isFinite(horizon) || horizon <= now) return now;
    const active = events.filter(e=>e.kind==='work-window' && !e.allDay && e.start<=now && now<e.end);
    // In optional work-window mode, overlapping active windows form one allowed interval.
    if (requireWindow && !active.length) return now;
    if (active.length) horizon = Math.min(horizon,Math.max(...active.map(e=>e.end)));
    return events.reduce((end, event) => {
      if (event.allDay || event.end <= now || ['work-window','transparent'].includes(event.kind)) return end;
      return Math.min(end, Math.max(now, event.start));
    }, horizon);
  }

  function availability(now, horizon, events, buffer = 10, options = {}) {
    if (!Number.isInteger(buffer) || buffer < 0) throw new Error('invalid buffer');
    const boundary = endOfFreeTime(now, horizon, events, options.requireWindow);
    const raw = Math.max(0, Math.floor((boundary - now) / MIN) - buffer);
    const steps = options.steps === undefined ? OPTIONS : options.steps;
    return {boundary, raw, minutes: steps === null ? raw :
      (steps.filter(m=>m<=raw).reduce((largest,m)=>Math.max(largest,m),0))};
  }

  function indexById(tasks) {
    const index = new Map();
    for (const task of tasks) {
      if (!task.id || index.has(task.id)) throw new Error('missing or duplicate task ID');
      index.set(task.id, task);
    }
    return index;
  }

  function prerequisitesMet(task, index) {
    return (task.after || []).every(id => id !== task.id &&
      index.has(id) && index.get(id).project === task.project && index.get(id).status === 'done');
  }

  function activePause(task, today) {
    return task.pauseUntil && task.pauseUntil > today;
  }

  function duration(task, budget) {
    if (!Number.isInteger(budget) || !Number.isInteger(task.minutes) || task.minutes <= 0 ||
        !Number.isInteger(task.actual || 0) || (task.actual || 0) < 0) return 0;
    // A task explicitly returned unfinished may need another minimum estimate.
    const remaining = Math.max(5, task.minutes - (task.actual || 0));
    return task.split && budget >= 5 ? Math.min(remaining, budget) : (remaining <= budget ? remaining : 0);
  }

  function rank(tasks, {today, device, minutes, now, exclude = [], project = null}) {
    const index = indexById(tasks);
    const omitted = new Set(exclude);
    return tasks.flatMap(task => {
      if ((project!==null && task.project!==project) || !['open','scheduled','prerequisite'].includes(task.status) || omitted.has(task.id) ||
          activePause(task, today) || !prerequisitesMet(task,index) ||
          (task.status === 'prerequisite' && !(task.after||[]).length) ||
          !(task.device === 'any' || task.device === device)) return [];
      if (task.status === 'scheduled' && (!task.eventId || !Number.isFinite(task.start) || task.start <= now)) return [];
      const use = duration(task, minutes);
      if (!use) return [];
      const due = task.due || '9999-12-31';
      return [{task, minutes:use, due, priority:PRIORITY[task.priority] ?? 1,
        reason: `${use}分 / ${task.due ? '期限 ' + task.due : '期限なし'} / ${task.device}`}];
    }).sort((a,b) => a.due.localeCompare(b.due) || a.priority-b.priority || a.task.id.localeCompare(b.task.id));
  }

  function breakSuggestion({now, minutes, events, hasCandidate, maxRest = 10}) {
    if (minutes < 5) return {kind:'none', minutes:0};
    const start = now - 90*MIN;
    if (events.some(e => ['break','blank'].includes(e.kind) && e.start < now && e.end >= now-15*MIN)) {
      return {kind:'recent', minutes:0};
    }
    const work = events.filter(e => e.kind === 'task' && !e.allDay)
      .map(e => [Math.max(e.start,start), Math.min(e.end,now)]).filter(([a,b]) => a < b)
      .sort((a,b) => a[0]-b[0]);
    let total = 0, end = start;
    for (const [a,b] of work) {
      total += Math.max(0,b-Math.max(a,end)); end = Math.max(end,b);
    }
    if (total >= 90*MIN) return {kind:'after-work',minutes:Math.min(maxRest,minutes)};
    if (!hasCandidate || minutes <= 15) return {kind:hasCandidate?'short-slot':'no-candidate',minutes:Math.min(maxRest,minutes)};
    return {kind:'none', minutes:0};
  }

  function startTask(tasks, calendar, ctx) {
    if (tasks.some(t => t.status === 'working')) throw new Error('finish the active task first');
    const selected = ctx.taskId ? indexById(tasks).get(ctx.taskId) : null;
    if (ctx.taskId && !selected) return null;
    if (selected && selected.status === 'scheduled' && selected.start <= ctx.now) {
      const event = calendar.find(e=>e.id===selected.eventId && e.taskId===selected.id && e.kind==='task');
      if (!event || event.allDay || event.start!==selected.start || event.end<=ctx.now) return null;
      const others = calendar.filter(e=>e!==event);
      const free = availability(ctx.now,Math.min(ctx.horizon,event.end+(ctx.buffer??10)*MIN),others,ctx.buffer,ctx.policy);
      const budget = Math.min(free.minutes,Math.floor((event.end-ctx.now)/MIN));
      const pick = rank(tasks.map(t=>t===selected?{...t,status:'open'}:t),
        {...ctx,minutes:budget}).find(x=>x.task.id===selected.id);
      if (!pick) return null;
      return {action:{kind:'move',taskId:selected.id,eventId:event.id,oldEnd:event.end,
        start:ctx.now,end:ctx.now+pick.minutes*MIN},replacement:null,reason:pick.reason};
    }
    const free = availability(ctx.now,ctx.horizon,calendar,ctx.buffer,ctx.policy);
    const first = rank(tasks,{...ctx,minutes:free.minutes}).find(x=>!selected || x.task.id===selected.id);
    if (!first) return null;
    const {task, minutes} = first;
    const action = {kind:'create',taskId:task.id,start:ctx.now,end:ctx.now+minutes*MIN};
    let replacement = null;
    if (task.status === 'scheduled') {
      const old = calendar.find(e => e.id === task.eventId && e.taskId === task.id && e.kind === 'task');
      if (!old || old.start !== task.start || old.end <= old.start || old.start <= ctx.now) throw new Error('scheduled event changed');
      action.kind = 'move'; action.eventId = old.id; action.oldEnd = old.end;
      if (ctx.refill !== false) {
        // Plan only; this does not create anything. Skip overlaps including outside appointments.
        const busy = calendar.some(e => e.id !== old.id && e.kind !== 'work-window' &&
          e.kind !== 'transparent' && !e.allDay && e.start < old.end && e.end > old.start);
        if (!busy) {
          const fit = rank(tasks.filter(t=>t.status !== 'scheduled' || t.id === task.id),
            {...ctx,project:null,minutes:Math.floor((old.end-old.start)/MIN),exclude:[task.id]})[0];
          if (fit) replacement = {kind:'create',taskId:fit.task.id,start:old.start,end:old.start+fit.minutes*MIN};
        }
      }
    }
    return {action,replacement,reason:first.reason};
  }

  function finishTask(tasks,id,elapsed,done) {
    if (!Number.isInteger(elapsed) || elapsed < 0 || typeof done !== 'boolean') throw new Error('invalid completion');
    const current = indexById(tasks).get(id);
    if (!current || current.status !== 'working') throw new Error('task is not in progress');
    if (!done && !current.split) throw new Error('task is not splittable');
    const next = tasks.map(t => t.id === id ? {...t,status:done?'done':'open',
      actual:(t.actual || 0)+elapsed,eventId:'',start:null} : t);
    const index = indexById(next);
    return next.map(t => t.project===current.project && t.status==='prerequisite' && (t.after||[]).length &&
      prerequisitesMet(t,index) ? {...t,status:'open'} : t);
  }

  function makeMonthlyTasks(rules,tasks,year,month) {
    if (!Number.isInteger(year) || year < 1000 || year > 9999 || !Number.isInteger(month) || month < 1 || month > 12) {
      throw new Error('invalid month');
    }
    indexById(tasks);
    const iso = n => [year,String(month).padStart(2,'0'),String(n).padStart(2,'0')].join('-');
    const days = new Date(Date.UTC(year,month,0)).getUTCDate();
    const existing = new Set(tasks.map(t=>t.id));
    return rules.flatMap(rule => {
      if (!rule.enabled) return [];
      if (!/^[A-Z0-9-]{1,30}$/.test(rule.id) || !Number.isInteger(rule.day) || rule.day<1 || rule.day>31) throw new Error('invalid recurring rule');
      const id = `${rule.id}-${iso(1).slice(0,7)}`;
      if (existing.has(id)) return [];
      existing.add(id);
      return [{...rule.task,id,status:'open',due:iso(Math.min(rule.day,days)),actual:0}];
    });
  }

  function monthlyPreview(tasks, slots, ctx) {
    const assigned = [];
    for (const slot of [...slots].sort((a,b)=>a.start-b.start)) {
      if (!Number.isFinite(slot.start) || !Number.isFinite(slot.end) || slot.start < ctx.now || slot.end <= slot.start) continue;
      let cursor = slot.start;
      const busy = (ctx.calendar || []).filter(e=>!e.allDay && !['work-window','transparent'].includes(e.kind) &&
        e.start < slot.end && e.end > slot.start).concat(assigned)
        .sort((a,b)=>a.start-b.start);
      busy.push({start:slot.end,end:slot.end});
      for (const event of busy) {
        const boundary = Math.min(slot.end,event.start);
        if (cursor >= slot.end) break;
        while (cursor < boundary) {
          const fit = rank(tasks.filter(t=>t.status !== 'scheduled'),{...ctx,
            today:slot.day,device:slot.device || ctx.device, minutes:Math.floor((boundary-cursor)/MIN),
            exclude:assigned.map(x=>x.taskId)})[0];
          if (!fit) break;
          const end = cursor+fit.minutes*MIN;
          assigned.push({kind:'create',taskId:fit.task.id,start:cursor,end});
          cursor = end;
        }
        cursor = Math.max(cursor,event.end);
      }
    }
    return assigned;
  }

  return {availability,rank,breakSuggestion,startTask,finishTask,makeMonthlyTasks,monthlyPreview};
})();
