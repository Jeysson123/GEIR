/**
 * Stories still missing from a GEIR: the stories finished (Closed / Resolved) in the team's
 * sprints that run from the sprint of the document's first story to the sprint of its last
 * one, minus the ones already in this GEIR or in the other GEIRs of its OneDrive folder.
 * Pure functions: Azure DevOps and OneDrive are read by the caller.
 */

/** One sprint of the team, as Azure DevOps lists it. */
export interface Sprint {
    id: string;
    name: string;
    path: string; // iteration path, e.g. "Project\\Team Sprint 20 - 2026"
    startDate: string; // YYYY-MM-DD, '' when the sprint has no dates
    finishDate: string;
}

/** What GEIR needs to know about a work item to place it and list it. */
export interface BacklogItem {
    id: string;
    title: string;
    workItemType: string;
    state: string;
    assignedTo: string;
    iterationPath: string;
    parentId: string;
    editUrl: string;
}

export interface MissingStory {
    id: string;
    title: string;
    workItemType: string;
    state: string;
    assignedTo: string;
    sprint: string;
    editUrl: string;
}

const same = (a: string, b: string) => a.trim().toLowerCase() === b.trim().toLowerCase();

/** Sprints in calendar order; the ones without dates keep the order Azure DevOps gave. */
export function orderSprints(sprints: Sprint[]): Sprint[] {
    return sprints
        .map((sprint, index) => ({ sprint, index }))
        .sort((a, b) => {
            const x = a.sprint.startDate || a.sprint.finishDate;
            const y = b.sprint.startDate || b.sprint.finishDate;
            return x && y && x !== y ? (x < y ? -1 : 1) : a.index - b.index;
        })
        .map((s) => s.sprint);
}

/**
 * The stories of the GEIR: for each task, its parent story when it has one, otherwise the
 * item itself (the GEIR can list the story directly).
 */
export function geirStories(taskIds: string[], items: Map<string, BacklogItem>): string[] {
    const stories = new Set<string>();
    for (const id of taskIds) {
        const parent = items.get(id)?.parentId;
        stories.add(parent && items.has(parent) ? parent : id);
    }
    return [...stories];
}

/**
 * The sprints from the earliest to the latest sprint of the given stories, both included.
 * Null when none of the stories is in one of the team's sprints.
 */
export function sprintRange(
    sprints: Sprint[],
    storyPaths: string[]
): { sprints: Sprint[]; first: Sprint; last: Sprint } | null {
    const ordered = orderSprints(sprints);
    const positions = storyPaths
        .map((p) => ordered.findIndex((s) => same(s.path, p)))
        .filter((i) => i >= 0);
    if (!positions.length) {
        return null;
    }
    const from = Math.min(...positions);
    const to = Math.max(...positions);
    return { sprints: ordered.slice(from, to + 1), first: ordered[from], last: ordered[to] };
}

/**
 * The team's current sprint on the board: the one whose dates contain `today`; otherwise the
 * last one already started; otherwise the last one. Index in `ordered`.
 */
export function currentSprintIndex(ordered: Sprint[], today: string): number {
    const inside = ordered.findIndex((s) => s.startDate && s.finishDate && s.startDate <= today && today <= s.finishDate);
    if (inside >= 0) {
        return inside;
    }
    let started = -1;
    ordered.forEach((s, i) => {
        if (s.startDate && s.startDate <= today) {
            started = i;
        }
    });
    return started >= 0 ? started : ordered.length - 1;
}

/**
 * Sprints to search for a GEIR: every sprint no GEIR of the year has delivered yet, up to the
 * current sprint on the board. It starts after the last sprint the other GEIRs cover (e.g.
 * CRQ… Sprint 17 → from Sprint 18) and ends at the current sprint (e.g. Sprint 24). With no
 * other GEIR it starts at the sprint of the document's first story.
 * `docPaths` are the iteration paths of the document's stories in document order;
 * `otherPaths` one list per other GEIR. Null when there is nothing to start from.
 */
export function pendingRange(
    sprints: Sprint[],
    docPaths: string[],
    otherPaths: string[][],
    today: string
): { sprints: Sprint[]; first: Sprint; last: Sprint; coveredUpTo: Sprint | null; current: Sprint } | null {
    const ordered = orderSprints(sprints);
    if (!ordered.length) {
        return null;
    }
    const position = (p: string) => ordered.findIndex((s) => same(s.path, p));
    const current = currentSprintIndex(ordered, today);
    let covered = -1;
    for (const paths of otherPaths) {
        const found = paths.map(position).filter((i) => i >= 0);
        // A GEIR of a future sprint (planned ahead) does not move the start.
        const end = found.length ? Math.max(...found) : -1;
        if (end >= 0 && end <= current) {
            covered = Math.max(covered, end);
        }
    }
    const located = docPaths.map(position).filter((i) => i >= 0);
    let from: number;
    if (covered >= 0) {
        from = Math.min(covered + 1, current);
    } else if (located.length) {
        from = Math.min(...located);
    } else {
        return null;
    }
    const to = Math.max(current, from);
    return {
        sprints: ordered.slice(from, to + 1),
        first: ordered[from],
        last: ordered[to],
        coveredUpTo: covered >= 0 ? ordered[covered] : null,
        current: ordered[current]
    };
}

/** Task-like types are part of a story, never a story of their own. */
const TASK_TYPES = /^(task|tarea)$/i;
/** Only finished work goes in a GEIR: what is still open in the backlog does not count. */
const DONE = /^(closed|resolved|cerrad[oa]|resuelt[oa])$/i;

/**
 * Closed or resolved items of the range that are not in any GEIR, in sprint order and then
 * by ID. `present` holds the task IDs of the GEIRs and their stories.
 */
export function missingStories(range: Sprint[], items: BacklogItem[], present: Set<string>): MissingStory[] {
    const order = (path: string) => range.findIndex((s) => same(s.path, path));
    return items
        .filter((item) => !present.has(item.id))
        .filter((item) => !TASK_TYPES.test(item.workItemType) && DONE.test(item.state.trim()))
        .filter((item) => order(item.iterationPath) >= 0)
        .sort((a, b) => order(a.iterationPath) - order(b.iterationPath) || Number(a.id) - Number(b.id))
        .map((item) => ({
            id: item.id,
            title: item.title,
            workItemType: item.workItemType,
            state: item.state,
            assignedTo: item.assignedTo,
            sprint: range[order(item.iterationPath)].name,
            editUrl: item.editUrl
        }));
}
