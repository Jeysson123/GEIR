import { BacklogItem, MissingStory, Sprint, geirStories, missingStories, sprintRange } from '../domain/admin/pending';
import { MOCK, UserError, azure, loadDocument, locate, readDocument } from './geir.service';
import { Session } from './session';

export interface PendingResult {
    sprints: { name: string; startDate: string; finishDate: string }[];
    first: { id: string; sprint: string };
    last: { id: string; sprint: string };
    inGeir: number; // stories of the GEIR
    missing: MissingStory[];
    warnings: string[];
}

/**
 * Admin option "historias que faltan": the stories of the team's sprints between the GEIR's
 * first and last story that the GEIR does not have yet. Only reads; the GEIR is not changed.
 */
export async function pendingStories(session: Session, input: string): Promise<PendingResult> {
    const stored = await readDocument(session, locate(input));
    if (!stored.data) {
        throw new UserError('Ese GEIR todavía no existe: ábrelo primero (paso 1).');
    }
    const taskIds = (await (await loadDocument(stored.data)).listTasks()).map((t) => t.id);
    if (!taskIds.length) {
        throw new UserError('El GEIR no tiene tareas todavía: agrega al menos una para saber desde qué sprint buscar.');
    }
    const reader = MOCK ? mockReader(taskIds) : await azureReader(session);
    const warnings: string[] = [];

    // 1. The GEIR's tasks and their stories, with the sprint each one is planned in.
    const known = new Map<string, BacklogItem>();
    const add = (list: BacklogItem[]) => list.forEach((item) => known.set(item.id, item));
    add(await reader.items(taskIds));
    const parents = taskIds.map((id) => known.get(id)?.parentId ?? '').filter((id) => id && !known.has(id));
    add(await reader.items(parents));
    taskIds.filter((id) => !known.has(id)).forEach((id) => warnings.push(`Azure DevOps no encontró la tarea ${id} del GEIR.`));
    const stories = geirStories(taskIds, known);

    // 2. The team's sprints from the first story's to the last one's.
    const sprints = await reader.sprints();
    const pathOf = (id: string) => known.get(id)?.iterationPath ?? '';
    const range = sprintRange(sprints, stories.map(pathOf));
    if (!range) {
        throw new UserError(
            'Las historias del GEIR no están en ningún sprint del equipo en Azure DevOps (revisa AZURE_TEAM en .env.local).'
        );
    }
    const storyIn = (sprint: Sprint) =>
        stories
            .filter((id) => pathOf(id).toLowerCase() === sprint.path.toLowerCase())
            .sort((a, b) => Number(a) - Number(b))[0] ?? '';

    // 3. Every story planned in those sprints, minus the ones the GEIR has.
    const ids = await reader.sprintItems(range.sprints);
    const present = new Set([...taskIds, ...stories]);
    const items = await reader.items(ids.filter((id) => !present.has(id)));
    return {
        sprints: range.sprints.map((s) => ({ name: s.name, startDate: s.startDate, finishDate: s.finishDate })),
        first: { id: storyIn(range.first), sprint: range.first.name },
        last: { id: storyIn(range.last), sprint: range.last.name },
        inGeir: stories.length,
        missing: missingStories(range.sprints, items, present),
        warnings
    };
}

interface Reader {
    items(ids: string[]): Promise<BacklogItem[]>;
    sprints(): Promise<Sprint[]>;
    sprintItems(sprints: Sprint[]): Promise<string[]>;
}

async function azureReader(session: Session): Promise<Reader> {
    const client = await azure(session);
    return {
        items: (ids) => (ids.length ? client.backlogItems(ids) : Promise.resolve([])),
        sprints: () => client.teamSprints(),
        async sprintItems(sprints) {
            const ids: string[] = [];
            for (const sprint of sprints) {
                const found = await client.sprintItemIds(sprint);
                if (found === null) {
                    // Server without the sprint API: one query for every sprint instead.
                    return client.sprintItemIdsByQuery(sprints);
                }
                ids.push(...found);
            }
            return ids;
        }
    };
}

/** Demo mode: five sprints; the GEIR's stories in the middle three, plus a few it lacks. */
function mockReader(taskIds: string[]): Reader {
    const sprints: Sprint[] = [18, 19, 20, 21, 22].map((n) => ({
        id: `s${n}`,
        name: `Sprint ${n} - 2026`,
        path: `Proyecto\\Sprint ${n} - 2026`,
        startDate: `2026-${String(Math.ceil(n / 2)).padStart(2, '0')}-${n % 2 ? '01' : '15'}`,
        finishDate: ''
    }));
    const inSprint = (i: number) => sprints[1 + (i % 3)].path;
    const item = (id: string, title: string, sprint: string, type = 'User Story', state = 'Active'): BacklogItem => ({
        id,
        title,
        workItemType: type,
        state,
        assignedTo: 'Usuario Demo',
        iterationPath: sprint,
        parentId: '',
        editUrl: `#${id}`
    });
    const geir = taskIds.map((id, i) => item(id, `Historia de demostración ${id}`, inSprint(i)));
    const others = [
        item('900101', 'Reporte de pedidos por cliente', sprints[1].path),
        item('900102', 'Corregir el filtro de fechas', sprints[2].path, 'Bug', 'New'),
        item('900103', 'Exportar el reporte a PDF', sprints[3].path),
        item('900104', 'Historia eliminada del backlog', sprints[2].path, 'User Story', 'Removed'),
        item('900105', 'Historia de un sprint anterior', sprints[0].path)
    ];
    const all = [...geir, ...others];
    return {
        items: async (ids) => all.filter((i) => ids.includes(i.id)),
        sprints: async () => sprints,
        sprintItems: async (range) => all.filter((i) => range.some((s) => s.path === i.iterationPath)).map((i) => i.id)
    };
}
