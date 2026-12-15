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
    /** Azure DevOps' own mark: 'past', 'current' or 'future' ('' when it does not say). */
    timeFrame?: string;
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
 * last one already started; otherwise the last one. Index in `ordered`. Azure DevOps' own "current" mark wins over the dates.
 */
export function currentSprintIndex(ordered: Sprint[], today: string): number {
    const marked = ordered.findIndex((s) => (s.timeFrame ?? '').toLowerCase() === 'current');
    if (marked >= 0) {
        return marked;
    }
    // When two sprints share a day (one ends as the next starts), the later one is current.
    let inside = -1;
    ordered.forEach((s, i) => {
        if (s.startDate && s.finishDate && s.startDate <= today && today <= s.finishDate) {
            inside = i;
        }
    });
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

/** The sprint number a name mentions: "CRQ12345 - Sprint - 17 - 2026" → 17. Null when none. */
export function sprintNumberIn(name: string): number | null {
    const match = /sprint\D{0,5}?(\d{1,3})(?!\d)/i.exec(name);
    return match ? Number(match[1]) : null;
}

/**
 * The number of a board sprint: "Sprint 17 - 2026" → 17, and also "S17", "17 - 2026" or
 * "2026.17": its only number that is not a year. Null when it has none or several.
 */
export function boardSprintNumber(name: string): number | null {
    const said = sprintNumberIn(name);
    if (said !== null) {
        return said;
    }
    const numbers = (name.match(/\d+/g) ?? []).filter((n) => !/^(19|20)\d{2}$/.test(n) && n.length <= 3);
    return numbers.length === 1 ? Number(numbers[0]) : null;
}

const yearIn = (name: string) => /(?:^|\D)((?:19|20)\d{2})(?!\d)/.exec(name)?.[1] ?? '';

/** One other GEIR of the year: where it is (folders and file name) and its stories' sprints. */
export interface OtherGeirSprints {
    where: string;
    paths: string[];
    /** When the GEIR file was created (YYYY-MM-DD); '' or absent when unknown. */
    created?: string;
}

const DAY = 86400000;
const days = (a: string, b: string) => (Date.parse(a) - Date.parse(b)) / DAY;

/**
 * The sprint another GEIR deployed, as an index in `ordered` (-1 when none, -2 when its name says a sprint the board does not have): the sprint its
 * folder or file name says, nearest name first ("CRQ12345 - Sprint - 17 - 2026/…" →
 * Sprint 17). A GEIR whose names say no sprint ("N - sprint N - …") is not deployed yet and
 * does not move the start; the sprints of its stories never decide it, since stories move.
 */
export function sprintOfGeir(ordered: Sprint[], other: OtherGeirSprints): number {
    const parts = other.where.split(/[\\/]/).filter(Boolean).reverse();
    for (const part of parts) {
        const n = sprintNumberIn(part.replace(/\.xls[xm]?$/i, ''));
        if (n === null) {
            continue;
        }
        const year = yearIn(part);
        const named = ordered
            .map((s, i) => ({ s, i }))
            .filter(({ s }) => boardSprintNumber(s.name) === n || boardSprintNumber(s.path.split('\\').pop() ?? '') === n);
        const sameYear = named.filter(({ s }) => year && (yearIn(s.name) === year || yearIn(s.path) === year));
        if (sameYear.length) {
            // The name says the sprint and its year ("Sprint - 17 - 2026"): trusted as it is.
            return sameYear[sameYear.length - 1].i;
        }
        let candidates = named;
        const created = other.created ?? '';
        if (created && !Number.isNaN(Date.parse(created))) {
            // A GEIR is written around its deploy: never months before its sprint starts (a
            // "Sprint 24" GEIR made in January is last year's Sprint 24), and the closest one wins.
            const start = (s: Sprint) => s.startDate || s.finishDate;
            candidates = candidates
                .filter(({ s }) => !start(s) || days(start(s), created) <= 45)
                .sort((a, b) => Math.abs(days(start(a.s) || created, created)) - Math.abs(days(start(b.s) || created, created)))
                .reverse();
        }
        const pick = candidates[candidates.length - 1];
        // The name says a sprint the board does not have: reported, never guessed.
        return pick ? pick.i : -2;
    }
    return -1;
}

/**
 * Sprints to search for a GEIR: every sprint no GEIR of the year has delivered yet, up to the
 * current sprint on the board. It starts after the last sprint the other GEIRs delivered (e.g.
 * CRQ… Sprint 17 → from Sprint 18) and ends at the current sprint (e.g. Sprint 24). With no
 * other GEIR it starts at the sprint of the document's first story.
 * `docPaths` are the iteration paths of the document's stories in document order.
 * `covers` has, for each other GEIR, the sprint it delivered (null when unknown). Null when
 * there is nothing to start from.
 */
export function pendingRange(
    sprints: Sprint[],
    docPaths: string[],
    others: OtherGeirSprints[],
    today: string
): {
    sprints: Sprint[];
    first: Sprint;
    last: Sprint;
    coveredUpTo: Sprint | null;
    current: Sprint;
    covers: (Sprint | null)[];
    /** Other GEIRs whose name says a sprint the board does not have (their `where`). */
    unmatched: string[];
} | null {
    const ordered = orderSprints(sprints);
    if (!ordered.length) {
        return null;
    }
    const position = (p: string) => ordered.findIndex((s) => same(s.path, p));
    const current = currentSprintIndex(ordered, today);
    const covers = others.map((other) => sprintOfGeir(ordered, other));
    // Change numbers grow over time: a GEIR whose CRQ is lower than another's cannot be a later
    // deploy (CRQ13000 "Sprint 24" after CRQ21000 "Sprint 17" is a name from another year).
    // Only names without their year are checked: "Sprint - 17 - 2026" is trusted as it is.
    const crq = others.map((o) => Number(/CRQ\s*-?\s*(\d{3,})/i.exec(o.where)?.[1] ?? NaN));
    const withYear = others.map((o, i) => {
        const s = covers[i] >= 0 ? ordered[covers[i]] : null;
        const year = s ? yearIn(s.name) || yearIn(s.path) : '';
        return !!year && o.where.split(/[\\/]/).some((part) => sprintNumberIn(part) !== null && yearIn(part) === year);
    });
    covers.forEach((end, i) => {
        if (end >= 0 && !withYear[i] && crq[i] && covers.some((other, j) => other >= 0 && crq[j] > crq[i] && other < end)) {
            covers[i] = -2;
        }
    });
    let covered = -1;
    for (const end of covers) {
        // A GEIR of a future sprint (planned ahead) does not move the start.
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
        current: ordered[current],
        covers: covers.map((i) => (i >= 0 ? ordered[i] : null)),
        unmatched: others.filter((_, i) => covers[i] === -2).map((o) => o.where)
    };
}

/** Task-like types are part of a story, never a story of their own. */
const TASK_TYPES = /^(task|tarea)$/i;
/** Only user stories and IMs go in a GEIR: bugs and every other type are left out. */
const STORY_TYPES = /^(user story|historia de usuario|im)$/i;
/** Only finished work goes in a GEIR: what is still open in the backlog does not count. */
const DONE = /^(closed|resolved|cerrad[oa]|resuelt[oa])$/i;

/**
 * Closed or resolved user stories and IMs of the range that are not in any GEIR, in sprint order and then
 * by ID. `present` holds the task IDs of the GEIRs and their stories.
 */
export function missingStories(range: Sprint[], items: BacklogItem[], present: Set<string>): MissingStory[] {
    const order = (path: string) => range.findIndex((s) => same(s.path, path));
    return items
        .filter((item) => !present.has(item.id))
        .filter((item) => !TASK_TYPES.test(item.workItemType) && STORY_TYPES.test(item.workItemType.trim()) && DONE.test(item.state.trim()))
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
