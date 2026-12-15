import { test } from 'node:test';
import assert from 'node:assert/strict';
import { BacklogItem, Sprint, currentSprintIndex, geirStories, missingStories, orderSprints, pendingRange, sprintNumberIn, sprintRange, boardSprintNumber } from '../../src/domain/admin/pending';
import { searchRoot } from '../../src/infrastructure/microsoft/onedrive-files.client';
import { sameGeir } from '../../src/application/pending.service';

const sprint = (n: number, startDate = `2026-${String(n).padStart(2, '0')}-01`): Sprint => ({
    id: `s${n}`,
    name: `Sprint ${n}`,
    path: `Proyecto\\Sprint ${n}`,
    startDate,
    finishDate: ''
});
const item = (id: string, n: number, extra: Partial<BacklogItem> = {}): BacklogItem => ({
    id,
    title: `Historia ${id}`,
    workItemType: 'User Story',
    state: 'Closed',
    assignedTo: '',
    iterationPath: `Proyecto\\Sprint ${n}`,
    parentId: '',
    editUrl: `#${id}`,
    ...extra
});

test('ordena los sprints por fecha aunque Azure DevOps los dé desordenados', () => {
    const ordered = orderSprints([sprint(3), sprint(1), sprint(2)]);
    assert.deepEqual(ordered.map((s) => s.name), ['Sprint 1', 'Sprint 2', 'Sprint 3']);
});

test('el rango va del sprint de la primera historia al de la última, ambos incluidos', () => {
    const sprints = [sprint(1), sprint(2), sprint(3), sprint(4), sprint(5)];
    const range = sprintRange(sprints, ['Proyecto\\Sprint 4', 'proyecto\\sprint 2', 'Otro\\Sprint 9']);
    assert.deepEqual(range?.sprints.map((s) => s.name), ['Sprint 2', 'Sprint 3', 'Sprint 4']);
    assert.equal(range?.first.name, 'Sprint 2');
    assert.equal(range?.last.name, 'Sprint 4');
    assert.equal(sprintRange(sprints, ['Otro\\Sprint 9']), null, 'sin sprints del equipo no hay rango');
});

test('una tarea del GEIR cuenta por su historia padre', () => {
    const items = new Map([
        ['100', item('100', 2, { workItemType: 'Task', parentId: '10' })],
        ['10', item('10', 2)],
        ['200', item('200', 3)]
    ]);
    assert.deepEqual(geirStories(['100', '200'], items).sort(), ['10', '200']);
});

test('faltan las historias cerradas o resueltas del rango que no están en ningún GEIR', () => {
    const range = [sprint(2), sprint(3)];
    const items = [
        item('31', 3),
        item('20', 2),
        item('32', 3, { state: 'Resolved' }),
        item('10', 2), // en el GEIR
        item('11', 3), // en otro GEIR de la carpeta
        item('21', 2, { workItemType: 'Task' }),
        item('22', 2, { state: 'Removed' }),
        item('23', 2, { state: 'Active' }), // todavía en el backlog
        item('24', 2, { state: 'New' }),
        item('40', 4), // fuera del rango
        item('25', 2, { workItemType: 'Bug' }), // los bugs no van
        item('26', 2, { workItemType: 'IM' })
    ];
    const missing = missingStories(range, items, new Set(['10', '11']));
    assert.deepEqual(
        missing.map((m) => [m.id, m.sprint]),
        [
            ['20', 'Sprint 2'],
            ['26', 'Sprint 2'],
            ['31', 'Sprint 3'],
            ['32', 'Sprint 3']
        ]
    );
});

test('busca desde el sprint siguiente al último que cubren los otros GEIR hasta el sprint actual del board', () => {
    // Sprints de dos semanas: el 15 empieza el 2026-07-01.
    const twoWeeks = (n: number): Sprint => {
        const start = new Date(Date.UTC(2026, 6, 1 + (n - 15) * 14));
        const finish = new Date(start.getTime() + 13 * 86400000);
        return { ...sprint(n), startDate: start.toISOString().slice(0, 10), finishDate: finish.toISOString().slice(0, 10) };
    };
    const sprints = [15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25].map(twoWeeks);
    const today = twoWeeks(24).startDate; // estamos en el sprint 24
    const p = (n: number) => `Proyecto\\Sprint ${n}`;

    const geir = (where: string, ...paths: string[]) => ({ where, paths });
    const range = pendingRange(sprints, [p(17), p(18)], [geir('CRQ1 - Sprint 10/a.xlsx', p(10)), geir('CRQ2 - Sprint 17/b.xlsx', p(16), p(17)), geir('CRQ3 - Sprint 25/c.xlsx', p(25))], today);
    assert.equal(range?.coveredUpTo?.name, 'Sprint 17', 'el GEIR del sprint 25 (planificado) no cuenta');
    assert.equal(range?.current.name, 'Sprint 24');
    assert.deepEqual(range?.sprints.map((s) => s.name), ['Sprint 18', 'Sprint 19', 'Sprint 20', 'Sprint 21', 'Sprint 22', 'Sprint 23', 'Sprint 24']);

    const alone = pendingRange(sprints, [p(20), p(21)], [], today);
    assert.deepEqual([alone?.first.name, alone?.last.name, alone?.coveredUpTo], ['Sprint 20', 'Sprint 24', null]);
    assert.equal(pendingRange(sprints, [], [], today), null, 'sin GEIR ni historias no hay desde dónde empezar');
});

test('el sprint de otro GEIR sale del nombre de su carpeta, aunque sus historias se movieran a sprints posteriores', () => {
    const sprints = Array.from({ length: 11 }, (_, i) => ({ ...sprint(15 + i), name: `Sprint ${15 + i} - 2026` }));
    const today = sprints[8].startDate; // Sprint 23
    const p = (n: number) => `Proyecto\\Sprint ${n}`;
    assert.equal(sprintNumberIn('CRQ12345 - Sprint - 17 - 2026'), 17);
    assert.equal(sprintNumberIn('CRQ10001 - Sprint 3-2026'), 3);
    assert.equal(sprintNumberIn('N - sprint N - Equipo'), null);

    const range = pendingRange(
        sprints,
        [p(21)],
        [
            { where: '/CRQ12345 - Sprint - 17 - 2026/GEIR.xlsx', paths: [p(17), p(19), p(20)] },
            { where: '/CRQ12000 - Sprint - 16 - 2026/sub/GEIR.xlsx', paths: [p(16)] },
            { where: '/N - sprint N - Scripting/GEIR de otro.xlsx', paths: [p(22), p(23)] }
        ],
        today
    );
    assert.equal(range?.coveredUpTo?.name, 'Sprint 17 - 2026', 'historias movidas al 19 y 20 no cuentan');
    assert.deepEqual(range?.covers.map((s) => s?.name), ['Sprint 17 - 2026', 'Sprint 16 - 2026', undefined], 'sin sprint en el nombre: no es un deploy');
    assert.equal(range?.first.name, 'Sprint 18 - 2026');
    assert.equal(range?.last.name, 'Sprint 23 - 2026');
});

test('el sprint actual es el que Azure DevOps marca como current, y si comparten día, el más nuevo', () => {
    const a = { ...sprint(1), startDate: '2026-01-01', finishDate: '2026-01-15' };
    const b = { ...sprint(2), startDate: '2026-01-15', finishDate: '2026-01-29' };
    assert.equal(currentSprintIndex([a, b], '2026-01-15'), 1);
    assert.equal(currentSprintIndex([{ ...a, timeFrame: 'current' }, b], '2026-01-20'), 0);
});

test('los otros GEIR se buscan en la carpeta del año del enlace', () => {
    const lib = '/personal/usuario/Documents';
    assert.equal(searchRoot(`${lib}/EQUIPO/Cambios/2026/N - sprint N/N - GEIR.xlsx`, 3, 2026), `${lib}/EQUIPO/Cambios/2026`);
    assert.equal(searchRoot(`${lib}/Cambios/2026/CRQ1 - Sprint 17/sub/N - GEIR.xlsx`, 3, 2026), `${lib}/Cambios/2026`);
    assert.equal(searchRoot(`${lib}/Cambios/2025/CRQ1/N - GEIR.xlsx`, 3, 2026), `${lib}/Cambios/2025`, 'otro año: el más cercano');
    assert.equal(searchRoot(`${lib}/Cambios/CRQ1/N - GEIR.xlsx`, 3, 2026), `${lib}/Cambios`, 'sin año: la carpeta de arriba');
    assert.equal(searchRoot(`${lib}/Cambios/N - GEIR.xlsx`, 3, 2026), `${lib}/Cambios`, 'nunca toda la biblioteca');
    assert.equal(searchRoot('C:\\GEIR\\2026\\CRQ1\\N - GEIR.xlsx', 1, 2026), 'C:\\GEIR\\2026');
});

test('una copia de este mismo GEIR no cuenta como otro GEIR', () => {
    assert.equal(sameGeir(['1', '2', '3', '4'], ['1', '2', '9']), true, 'tiene la mitad de sus tareas');
    assert.equal(sameGeir(['1', '2', '3', '4'], ['1', '9']), false);
    assert.equal(sameGeir([], ['1']), false);
});

test('el número de un sprint del board aunque no diga "Sprint"', () => {
    assert.deepEqual(['Sprint 17 - 2026', 'S17', '2026.17', '17 - 2026', 'Equipo 2026'].map(boardSprintNumber), [17, 17, 17, 17, null]);
    const sprints = [17, 18, 19].map((n) => ({ ...sprint(n), name: `S${n}`, path: `Proyecto\\2026\\S${n}` }));
    const p = (n: number) => `Proyecto\\2026\\S${n}`;
    const range = pendingRange(sprints, [p(19)], [{ where: 'CRQ1 - Sprint - 17 - 2026/G.xlsx', paths: [] }, { where: 'CRQ2 - Sprint - 40/G.xlsx', paths: [] }], sprints[2].startDate);
    assert.equal(range?.first.name, 'S18');
    assert.deepEqual(range?.unmatched, ['CRQ2 - Sprint - 40/G.xlsx']);
});

test('un "Sprint 24" creado a inicio de año es el del año pasado, no el actual', () => {
    const sprints = [
        { ...sprint(24), name: 'Equipo Sprint 24 - 2025', path: 'P\\Equipo Sprint 24 - 2025', startDate: '2025-12-01', finishDate: '2025-12-14' },
        ...[3, 17, 18, 23, 24].map((n, i) => ({ ...sprint(n), name: `Equipo Sprint ${n} - 2026`, path: `P\\Equipo Sprint ${n} - 2026`, startDate: ['2026-02-01', '2026-08-15', '2026-09-01', '2026-11-15', '2026-12-01'][i], finishDate: ['2026-02-14', '2026-08-31', '2026-09-14', '2026-11-30', '2026-12-31'][i] }))
    ];
    const range = pendingRange(
        sprints,
        ['P\\Equipo Sprint 24 - 2026'],
        [
            { where: 'CRQ1 - Sprint 24/GEIR.xlsx', paths: [], created: '2026-01-08' },
            { where: 'CRQ2 - Sprint - 17 - 2026/GEIR.xlsx', paths: [], created: '2026-08-30' },
            { where: 'CRQ3 - Sprint 3-2026/GEIR.xlsx', paths: [], created: '2026-02-12' }
        ],
        '2026-12-15'
    );
    assert.deepEqual(range?.covers.map((s) => s?.name), ['Equipo Sprint 24 - 2025', 'Equipo Sprint 17 - 2026', 'Equipo Sprint 3 - 2026']);
    assert.deepEqual(range?.sprints.map((s) => s.name), ['Equipo Sprint 18 - 2026', 'Equipo Sprint 23 - 2026', 'Equipo Sprint 24 - 2026']);
    const without = pendingRange(sprints.slice(1), ['P\\Equipo Sprint 24 - 2026'], [{ where: 'CRQ1 - Sprint 24/GEIR.xlsx', paths: [], created: '2026-01-08' }], '2026-12-15');
    assert.deepEqual(without?.unmatched, ['CRQ1 - Sprint 24/GEIR.xlsx'], 'sin el sprint del año pasado en el board: aviso, no deploy');
    const late = pendingRange(
        sprints.slice(1),
        ['P\\Equipo Sprint 24 - 2026'],
        [
            { where: 'CRQ13000 - Sprint 24/GEIR.xlsx', paths: [], created: '2026-12-01' },
            { where: 'CRQ21000 - Sprint - 17 - 2026/GEIR.xlsx', paths: [] }
        ],
        '2026-12-15'
    );
    assert.equal(late?.first.name, 'Equipo Sprint 18 - 2026', 'un CRQ más viejo no es un deploy más nuevo');
    assert.deepEqual(late?.unmatched, ['CRQ13000 - Sprint 24/GEIR.xlsx']);
});

test('una carpeta con sprint y año es el último deploy aunque el GEIR se creara antes o haya un CRQ más nuevo', () => {
    const sprints = [16, 17, 18, 24].map((n, i) => ({ ...sprint(n), name: `Equipo Sprint ${n} - 2026`, path: `P\\Equipo Sprint ${n} - 2026`, startDate: ['2026-08-01', '2026-08-15', '2026-09-01', '2026-12-01'][i], finishDate: ['2026-08-14', '2026-08-31', '2026-09-14', '2026-12-31'][i] }));
    const range = pendingRange(
        sprints,
        ['P\\Equipo Sprint 24 - 2026'],
        [
            { where: 'CRQ2 - Sprint - 17 - 2026/GEIR.xlsx', paths: [], created: '2026-05-01' },
            { where: 'CRQ3 - Sprint - 16 - 2026/GEIR.xlsx', paths: [], created: '2026-08-10' }
        ],
        '2026-12-15'
    );
    assert.equal(range?.coveredUpTo?.name, 'Equipo Sprint 17 - 2026');
    assert.equal(range?.first.name, 'Equipo Sprint 18 - 2026', 'el sprint desplegado no se vuelve a buscar');
});
