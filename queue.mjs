// Reconstructed demo; no dependency on the original Apps Script.
export function selectTasks(tasks, today, device, available) {
  const rank = { high: 0, normal: 1, low: 2 };
  const compare = (a, b) => {
    const aDue = a.due || "9999-12-31";
    const bDue = b.due || "9999-12-31";
    return Number(aDue > today) - Number(bDue > today)
      || aDue.localeCompare(bDue)
      || rank[a.priority] - rank[b.priority];
  };
  const matches = t => (device === "any" || t.device === "any" || t.device === device) && t.minutes <= available;
  const eligible = tasks.filter(t => t.status === "open" && matches(t)).sort(compare);
  return { eligible, waiting: tasks.filter(t => t.status === "waiting"),
    done: tasks.filter(t => t.status === "done"), unavailable: tasks.filter(t => t.status === "open" && !matches(t)) };
}

export function advanceStatus(tasks, id) {
  return tasks.map(t => t.id === id && t.status === "open" ? { ...t, status: "done" } : t);
}
