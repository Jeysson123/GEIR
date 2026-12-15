import * as fs from 'fs';
import * as path from 'path';
import { BacklogItem, MissingStory, Sprint, geirStories, missingStories, pendingRange, sprintRange } from '../domain/admin/pending';
import { AzureAuthError } from '../infrastructure/azure-devops/azure-devops.client';
import { DocumentLocation, isWorkbookFile, searchRoot } from '../infrastructure/microsoft/onedrive-files.client';
import { MOCK, UserError, azure, loadDocument, locate, readDocument, withMicrosoft } from './geir.service';
import { Session } from './session';

export interface PendingResult {
    sprints: { name: string; startDate: string; finishDate: string }[];
    first: { id: string; sprint: string };
    last: { id: string; sprint: string };
    /** Last sprint the other GEIRs of the year already cover ('' when none), and the board's current one. */
    coveredUpTo: string;
    current: string;
    inGeir: number; // stories of the GEIR
    /** The other GEIRs of the year folder, with how many tasks each has. */
    others: { folder: string; files: { name: string; tasks: number; sprint: string }[] };
    missing: MissingStory[];
    warnings: string[];
}

/**
 * Admin option "historias que faltan": the stories finished (Closed / Resolved) in the sprints
 * no GEIR of the year has delivered yet, up to the current sprint on the board, that are
 * neither in this GEIR nor in the other GEIRs of the year folder. Only reads.
 */
export async function pendingStories(session: Session, input: string): Promise<PendingResult> {
    const location = locate(input);
    const stored = await readDocument(session, location);
    if (!stored.data) {
        throw new UserError('Ese GEIR todavía no existe: ábrelo primero (paso 1).');
    }
    const taskIds = (await (await loadDocument(stored.data)).listTasks()).map((t) => t.id);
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

    // 2. The other GEIRs of the year: what they have is not missing, and the sprints they
    //    cover are already delivered.
    const others = await otherGeirs(session, location, taskIds, warnings);
    const otherIds = [...new Set(others.files.flatMap((f) => f.ids))];
    await withParents(otherIds);
    const present = new Set([...taskIds, ...stories, ...otherIds, ...geirStories(otherIds, known)]);

    // 3. The sprints nobody delivered yet, up to the current sprint on the board.
    const sprints = await reader.sprints();
    const pathOf = (id: string) => known.get(id)?.iterationPath ?? '';
    const range = pendingRange(
        sprints,
        stories.map(pathOf),
        others.files.map((f) => ({ where: f.where, created: f.created, paths: geirStories(f.ids, known).map(pathOf) })),
        new Date().toISOString().slice(0, 10)
    );
    if (!range) {
        throw new UserError(
            taskIds.length || !sprints.length
                ? 'Las historias del GEIR no están en ningún sprint del equipo en Azure DevOps (revisa AZURE_TEAM en .env.local).'
                : 'No se encontraron otros GEIR del año y este no tiene tareas: agrega al menos una para saber desde qué sprint buscar.'
        );
    }
    for (const where of range.unmatched) {
        warnings.push(
            `"${where}" dice un sprint que no cuadra con el board ni con el orden de los CRQ, así que no se tomó como deploy. ` +
                `Sprints del board: ${sprints.slice(-6).map((s) => s.name).join(', ')}.`
        );
    }
    const storyIn = (sprint: Sprint) =>
        stories.find((id) => sprintRange([sprint], [pathOf(id)])) ?? '';

    // 4. Every story planned in those sprints, minus the ones some GEIR has; only Closed / Resolved.
    const ids = await reader.sprintItems(range.sprints);
    const items = await reader.items(ids.filter((id) => !present.has(id)));
    return {
        sprints: range.sprints.map((s) => ({ name: s.name, startDate: s.startDate, finishDate: s.finishDate })),
        first: { id: storyIn(range.first), sprint: range.first.name },
        last: { id: storyIn(range.last), sprint: range.last.name },
        coveredUpTo: range.coveredUpTo?.name ?? '',
        current: range.current.name,
        inGeir: stories.length,
        others: {
            folder: others.folder,
            files: others.files.map((f, i) => ({ name: f.name, tasks: f.ids.length, sprint: range.covers[i]?.name ?? '' }))
        },
        missing: missingStories(range.sprints, items, present),
        warnings
    };
}

interface OtherGeir {
    name: string;
    /** Path below the year folder (folders and file name): it usually says the sprint. */
    where: string;
    /** When the file was created (YYYY-MM-DD, '' when unknown): picks the year of its sprint. */
    created: string;
    ids: string[];
}

/**
 * Reads the task IDs of the other GEIRs of the year (see geirFilesAround). Every workbook is
 * opened; the ones without the GEIR sheets (plans, evidences) are skipped quietly.
 */
async function otherGeirs(
    session: Session,
    location: DocumentLocation,
    ownIds: string[],
    warnings: string[]
): Promise<{ folder: string; files: OtherGeir[] }> {
    let folder: string;
    let found: { name: string; where: string; created: string; location: DocumentLocation }[];
    try {
        if (location.kind === 'local') {
            ({ folder, found } = localGeirsAround(location.filePath));
        } else {
            const around = await withMicrosoft(session, (client) => client.geirFilesAround(location));
            folder = `${new URL(around.siteUrl).origin}${around.folder}`;
            found = around.files.map((serverRelativePath, i) => ({
                name: path.posix.basename(serverRelativePath),
                where: serverRelativePath.slice(around.folder.length),
                created: around.created[i] ?? '',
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
            if (!stored.data) {
                continue;
            }
            let tasks;
            try {
                tasks = await (await loadDocument(stored.data)).listTasks();
            } catch {
                continue; // not a GEIR
            }
            const ids = tasks.map((t) => t.id);
            if (sameGeir(ownIds, ids)) {
                continue; // this GEIR itself (another link to it) or a copy of it
            }
            files.push({ name: file.name, where: file.where, created: file.created, ids });
        } catch (error: any) {
            warnings.push(`No se pudo leer ${file.name}: ${error.message}`);
        }
    }
    return { folder, files };
}

/**
 * True when a workbook of the folder is this same GEIR, reached by another link, or a copy of
 * it: it has at least half of this GEIR's tasks. It must not count as another GEIR, or its
 * own folder name would mark this GEIR's sprints as delivered.
 */
export function sameGeir(ownIds: string[], ids: string[]): boolean {
    if (!ownIds.length || !ids.length) {
        return false;
    }
    const theirs = new Set(ids);
    return ownIds.filter((id) => theirs.has(id)).length * 2 >= ownIds.length;
}

/** Same rule as geirFilesAround, on disk: the year folder above the document, three levels down. */
function localGeirsAround(filePath: string, limit = 120) {
    const self = path.resolve(filePath).toLowerCase();
    const root = searchRoot(path.resolve(filePath), 1);
    const found: { name: string; where: string; created: string; location: DocumentLocation }[] = [];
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
            if (entry.isFile() && isWorkbookFile(entry.name) && full.toLowerCase() !== self) {
                let created = '';
                try {
                    const stat = fs.statSync(full);
                    created = (stat.birthtimeMs ? stat.birthtime : stat.mtime).toISOString().slice(0, 10);
                } catch {
                    /* no date */
                }
                found.push({ name: entry.name, where: path.relative(root, full), created, location: { kind: 'local', filePath: full } });
            } else if (entry.isDirectory() && level < 3 && !entry.name.startsWith('.') && entry.name !== 'node_modules') {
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
            // The sprint API only lists the team's area paths; the query finds every story of
            // those sprints, whatever its area. Both together, so none is left out.
            const ids = new Set<string>();
            let queried = false;
            try {
                (await client.sprintItemIdsByQuery(sprints)).forEach((id) => ids.add(id));
                queried = true;
            } catch (error) {
                if (error instanceof AzureAuthError) {
                    throw error;
                }
            }
            for (const sprint of sprints) {
                const found = await client.sprintItemIds(sprint);
                if (found === null && !queried) {
                    return client.sprintItemIdsByQuery(sprints);
                }
                (found ?? []).forEach((id) => ids.add(id));
            }
            return [...ids];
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
        item('900106', 'Historia todavía en el backlog', sprints[2].path, 'User Story', 'Active'),
        item('900107', 'Historia cerrada en el sprint actual', sprints[4].path)
    ];
    const all = [...geir, ...others];
    return {
        items: async (ids) => all.filter((i) => ids.includes(i.id)),
        sprints: async () => sprints,
        sprintItems: async (range) => all.filter((i) => range.some((s) => s.path === i.iterationPath)).map((i) => i.id)
    };
}
