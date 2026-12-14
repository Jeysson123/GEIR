import { test } from 'node:test';
import assert from 'node:assert/strict';
import { BacklogItem, Sprint, geirStories, missingStories, orderSprints, sprintRange } from '../../src/domain/admin/pending';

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
        item('40', 4) // fuera del rango
    ];
    const missing = missingStories(range, items, new Set(['10', '11']));
    assert.deepEqual(
        missing.map((m) => [m.id, m.sprint]),
        [
            ['20', 'Sprint 2'],
            ['31', 'Sprint 3'],
            ['32', 'Sprint 3']
        ]
    );
});
