import * as fs from 'fs';
import * as path from 'path';
import { BacklogItem, MissingStory, Sprint, geirStories, missingStories, sprintRange } from '../domain/admin/pending';
import { DocumentLocation, isGeirFile } from '../infrastructure/microsoft/onedrive-files.client';
import { MOCK, UserError, azure, loadDocument, locate, readDocument, withMicrosoft } from './geir.service';
import { Session } from './session';

export interface PendingResult {
    sprints: { name: string; startDate: string; finishDate: string }[];
    first: { id: string; sprint: string };
    last: { id: string; sprint: string };
    inGeir: number; // stories of the GEIR
    /** The other GEIRs read from the same OneDrive folder, with how many tasks each has. */
    others: { folder: string; files: { name: string; tasks: number }[] };
    missing: MissingStory[];
    warnings: string[];
}

/**
 * Admin option "historias que faltan": the stories finished (Closed / Resolved) in the team's
 * sprints from the sprint of the document's first story to the sprint of its last one, that
 * are neither in this GEIR nor in the other GEIRs of its OneDrive folder. Only reads.
 */
export async function pendingStories(session: Session, input: string): Promise<PendingResult> {
    const location = locate(input);
    const stored = await readDocument(session, location);
    if (!stored.data) {
        throw new UserError('Ese GEIR todavía no existe: ábrelo primero (paso 1).');
    }
    const taskIds = (await (await loadDocument(stored.data)).listTasks()).map((t) => t.id);
    if (!taskIds.length) {
        throw new UserError('El GEIR no tiene tareas todavía: agrega al menos una para saber desde qué sprint buscar.');
    }
    const reader = MOCK ? mockReader(taskIds) : await azureReader(session);
    const warnings: string[] = [];

    // 1. The GEIR's tasks and their stories (in document order), with the sprint of each one.
    const known = new Map<string, BacklogItem>();
    const add = (list: BacklogItem[]) => list.forEach((item) => known.set(item.id, item));
    const withParents = async (ids: string[]) => {
        add(await reader.items(ids.filter((id) => !known.has(id))));
        add(await reader.items(ids.map((id) => known.get(id)?.parentId ?? '').filter((id) => id && !known.has(id))));
    };
    await withParents(taskIds);
    taskIds.filter((id) => !known.has(id)).forEach((id) => warnings.push(`Azure DevOps no encontró la tarea ${id} del GEIR.`));
    const stories = geirStories(taskIds, known);

    // 2. The sprints from the first story of the document to the last one.
    const sprints = await reader.sprints();
    const pathOf = (id: string) => known.get(id)?.iterationPath ?? '';
    const inSprint = stories.filter((id) => sprintRange(sprints, [pathOf(id)]));
    const firstId = inSprint[0];
    const lastId = inSprint[inSprint.length - 1];
    const range = firstId ? sprintRange(sprints, [pathOf(firstId), pathOf(lastId)]) : null;
    if (!range) {
        throw new UserError(
            'Las historias del GEIR no están en ningún sprint del equipo en Azure DevOps (revisa AZURE_TEAM en .env.local).'
        );
    }
    const sprintOf = (id: string) => sprintRange(sprints, [pathOf(id)])!.first.name;

    // 3. The other GEIRs of the folder: what they have is not missing either.
    const others = await otherGeirs(session, location, warnings);
    const otherIds = [...new Set(others.files.flatMap((f) => f.ids))];
    await withParents(otherIds);
    const present = new Set([...taskIds, ...stories, ...otherIds, ...geirStories(otherIds, known)]);

    // 4. Every story planned in those sprints, minus the ones some GEIR has; only Closed / Resolved.
    const ids = await reader.sprintItems(range.sprints);
    const items = await reader.items(ids.filter((id) => !present.has(id)));
    return {
        sprints: range.sprints.map((s) => ({ name: s.name, startDate: s.startDate, finishDate: s.finishDate })),
        first: { id: firstId, sprint: sprintOf(firstId) },
        last: { id: lastId, sprint: sprintOf(lastId) },
        inGeir: stories.length,
        others: { folder: others.folder, files: others.files.map((f) => ({ name: f.name, tasks: f.ids.length })) },
        missing: missingStories(range.sprints, items, present),
        warnings
    };
}

interface OtherGeir {
    name: string;
    ids: string[];
}

/** Reads the task IDs of the other GEIRs around the document (see geirFilesAround). */
async function otherGeirs(
    session: Session,
    location: DocumentLocation,
    warnings: string[]
): Promise<{ folder: string; files: OtherGeir[] }> {
    let folder: string;
    let found: { name: string; location: DocumentLocation }[];
    try {
        if (location.kind === 'local') {
            ({ folder, found } = localGeirsAround(location.filePath));
        } else {
            const around = await withMicrosoft(session, (client) => client.geirFilesAround(location));
            folder = `${new URL(around.siteUrl).origin}${around.folder}`;
            found = around.files.map((serverRelativePath) => ({
                name: path.posix.basename(serverRelativePath),
                location: { kind: 'sharepoint', siteUrl: around.siteUrl, serverRelativePath }
            }));
        }
    } catch (error: any) {
        warnings.push(`No se pudieron revisar los demás GEIR de la carpeta: ${error.message}`);
        return { folder: '', files: [] };
    }
    const files: OtherGeir[] = [];
    for (const file of found) {
        try {
            const stored = await readDocument(session, file.location);
            if (stored.data) {
                const tasks = await (await loadDocument(stored.data)).listTasks();
                files.push({ name: file.name, ids: tasks.map((t) => t.id) });
            }
        } catch (error: any) {
            warnings.push(`No se pudo leer ${file.name}: ${error.message}`);
        }
    }
    return { folder, files };
}

/** Same rule as geirFilesAround, on disk: the parent of the document's folder, two levels down. */
function localGeirsAround(filePath: string, limit = 60) {
    const self = path.resolve(filePath).toLowerCase();
    const own = path.dirname(path.resolve(filePath));
    const parent = path.dirname(own);
    const root = parent !== own && path.dirname(parent) !== parent ? parent : own;
    const found: { name: string; location: DocumentLocation }[] = [];
    const walk = (folder: string, level: number) => {
        let entries: fs.Dirent[];
        try {
            entries = fs.readdirSync(folder, { withFileTypes: true });
        } catch {
            return;
        }
        for (const entry of entries) {
            const full = path.join(folder, entry.name);
            if (found.length >= limit) {
                return;
            }
            if (entry.isFile() && isGeirFile(entry.name) && full.toLowerCase() !== self) {
                found.push({ name: entry.name, location: { kind: 'local', filePath: full } });
            } else if (entry.isDirectory() && level < 2 && !entry.name.startsWith('.') && entry.name !== 'node_modules') {
                walk(full, level + 1);
            }
        }
    };
    walk(root, 0);
    return { folder: root, found };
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
    const inSprint = (i: number) => sprints[1 + Math.min(i, 2)].path;
    const item = (id: string, title: string, sprint: string, type = 'User Story', state = 'Closed'): BacklogItem => ({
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
        item('900102', 'Corregir el filtro de fechas', sprints[2].path, 'Bug', 'Resolved'),
        item('900103', 'Exportar el reporte a PDF', sprints[3].path),
        item('900104', 'Historia eliminada del backlog', sprints[2].path, 'User Story', 'Removed'),
        item('900105', 'Historia de un sprint anterior', sprints[0].path),
        item('900106', 'Historia todavía en el backlog', sprints[2].path, 'User Story', 'Active')
    ];
    const all = [...geir, ...others];
    return {
        items: async (ids) => all.filter((i) => ids.includes(i.id)),
        sprints: async () => sprints,
        sprintItems: async (range) => all.filter((i) => range.some((s) => s.path === i.iterationPath)).map((i) => i.id)
    };
}
