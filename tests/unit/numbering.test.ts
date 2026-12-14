import { test } from 'node:test';
import assert from 'node:assert/strict';
import * as fs from 'fs';
import * as path from 'path';
import { GeirDocument, SHEETS, emptyTask } from '../../src/domain/document';

const TEMPLATE = fs.readFileSync(path.resolve(__dirname, '../../templates/N - GEIR.xlsx'));

async function descriptionLines(doc: GeirDocument): Promise<{ wants: string[]; benefits: string[] }> {
    const ws = await (doc as any).sheet(SHEETS.description);
    const layout = await (doc as any).descriptionLayout(ws);
    const read = async (rows: number[]) => {
        const out: string[] = [];
        for (const r of rows.slice(1)) {
            const text = await ws.displayText(`B${r}`);
            if (text) out.push(text);
        }
        return out;
    };
    return { wants: await read(layout.wantRows), benefits: await read(layout.benefitRows) };
}

test('ordena "Yo Quiero" y "Para Que" cronológicamente y numera 1, 2, 3… sin saltos', async () => {
    let doc = await GeirDocument.load(TEMPLATE);
    for (const [id, title] of [['100001', 'Uno'], ['100002', 'Dos'], ['100003', 'Tres']]) {
        await doc.upsertTask({ ...emptyTask(id), title, benefit: `Beneficio ${title}` });
    }
    doc = await GeirDocument.load(await doc.save());

    // A file numbered by hand with gaps (1, 5, 9), lines out of chronological order and the
    // benefits listed in yet another order.
    const ws = await (doc as any).sheet(SHEETS.description);
    const layout = await (doc as any).descriptionLayout(ws);
    const [w1, w2, w3] = layout.wantRows.slice(1);
    const [b1, b2, b3] = layout.benefitRows.slice(1);
    ws.setText(`B${w1}`, '5 - : 100002 : Dos');
    ws.setText(`B${w2}`, '1 - : 100001 : Uno');
    ws.setText(`B${w3}`, '9 - 2026-REQ-0101: 100003 - Tres');
    ws.setText(`B${b1}`, '9 - Beneficio Tres');
    ws.setText(`B${b2}`, '1 - Beneficio Uno');
    ws.setText(`B${b3}`, '5 - Beneficio Dos');

    // Any save puts it in order again.
    await doc.upsertTask({ ...emptyTask('100004'), title: 'Cuatro', benefit: 'Beneficio Cuatro' });
    let lines = await descriptionLines(doc);
    assert.deepEqual(lines.wants, [
        '1 - : 100001 : Uno',
        '2 - : 100002 : Dos',
        '3 - 2026-REQ-0101: 100003 - Tres',
        '4 - : 100004 : Cuatro'
    ]);
    assert.deepEqual(lines.benefits, [
        '1 - Beneficio Uno',
        '2 - Beneficio Dos',
        '3 - Beneficio Tres',
        '4 - Beneficio Cuatro'
    ]);
    assert.deepEqual((await doc.listTasks()).map((t) => t.number), [1, 2, 3, 4]);

    // Deleting one closes the gap.
    await doc.deleteTask('100002');
    doc = await GeirDocument.load(await doc.save());
    lines = await descriptionLines(doc);
    assert.deepEqual(lines.wants, ['1 - : 100001 : Uno', '2 - 2026-REQ-0101: 100003 - Tres', '3 - : 100004 : Cuatro']);
    assert.deepEqual(lines.benefits, ['1 - Beneficio Uno', '2 - Beneficio Tres', '3 - Beneficio Cuatro']);
    assert.equal((await doc.readTask('100004'))?.benefit, 'Beneficio Cuatro');
});
