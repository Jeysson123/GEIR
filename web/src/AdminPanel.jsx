import React from 'react';
import { api } from './api';
import Icon from './icons';

var DRAFT_KEY = 'geir.adminDraft';
var REQUIREMENT = /\b\d{4}-[A-Za-z]+-\d+(?:-\d+)?\b/g;

function loadDraft() {
    try {
        return JSON.parse(window.sessionStorage.getItem(DRAFT_KEY)) || {};
    } catch (e) {
        return {};
    }
}

function saveDraft(draft) {
    try {
        window.sessionStorage.setItem(DRAFT_KEY, JSON.stringify(draft));
    } catch (e) {
        // Only a convenience: the form still works without it.
    }
}

function size(bytes) {
    return bytes >= 1024 * 1024 ? (bytes / 1024 / 1024).toFixed(1) + ' MB' : Math.max(1, Math.round(bytes / 1024)) + ' KB';
}

function shortDate(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
    return m ? m[3] + '/' + m[2] + '/' + m[1] : '';
}

/** "Usuario Uno (Empresa) <Usuario_Uno@example.com>" → "Usuario Uno". */
function recipientName(address) {
    var name = address.replace(/<[^>]*>/, '').replace(/\([^)]*\)/, '').replace(/"/g, '').trim();
    return name || address.replace(/[<>]/g, '');
}

var BUILD_BADGE = { compilando: 'badge-edit', listo: 'badge-new', error: 'badge-warn', omitido: 'badge-warn' };
var BUILD_REASON = {
    cambio: 'cambiado en la rama',
    depende: 'usa un proyecto cambiado',
    falta: 'librería que falta en Maven'
};

var KINDS = [
    { kind: 'geir', title: 'Documento GEIR', icon: 'sheet' },
    { kind: 'derivado', title: 'Documentos para aprobación', icon: 'folderOpen' },
    { kind: 'sprint', title: 'Lista de historias del sprint', icon: 'table' },
    { kind: 'correo', title: 'Correos que no llegaron a Outlook (.eml)', icon: 'mailDraft' }
];

/**
 * Third card: relates requirements to the user stories, fills the GEIR (request IDs,
 * work plan), derives the approval workbooks and the sprint list, and prepares e-mail
 * drafts next to the GEIR. Nothing is sent.
 */
export default class AdminPanel extends React.Component {
    constructor(props) {
        super(props);
        var draft = loadDraft();
        this.state = {
            cambio: draft.cambio || '',
            geir: draft.geir || '',
            sprint: draft.sprint || '',
            fechaPase: draft.fechaPase || '',
            requerimientos: draft.requerimientos || '',
            rama: draft.rama || '',
            carpeta: draft.carpeta || '',
            folder: { folder: '', editable: false },
            busy: false,
            build: null,
            buildError: '',
            startingBuild: false,
            error: '',
            result: null,
            downloading: '',
            showPending: false,
            pending: null,
            pendingBusy: false,
            pendingError: '',
            addMode: false,
            selected: {},
            adding: false,
            addResult: null,
            addError: ''
        };
        this.generate = this.generate.bind(this);
        this.compile = this.compile.bind(this);
        this.togglePending = this.togglePending.bind(this);
        this.loadPending = this.loadPending.bind(this);
        this.toggleAddMode = this.toggleAddMode.bind(this);
        this.addPending = this.addPending.bind(this);
        this.poll = null;
    }

    componentDidMount() {
        api.adminBuildDefaults().then(
            (folder) => this.setState({ folder: folder }),
            () => undefined
        );
    }

    componentDidUpdate(previous) {
        // Another GEIR: its missing stories are different.
        if (previous.location !== this.props.location && (this.state.showPending || this.state.pending)) {
            this.setState({ showPending: false, pending: null, pendingError: '', addMode: false, addResult: null, addError: '' });
        }
    }

    togglePending(e) {
        var on = e.target.checked;
        this.setState({ showPending: on, pendingError: '' }, () => {
            if (on) {
                this.loadPending();
            }
        });
    }

    loadPending() {
        if (this.state.pendingBusy || !this.props.location) {
            return;
        }
        this.setState({ pendingBusy: true, pendingError: '' });
        api.adminPending(this.props.location).then(
            (pending) => {
                // Every missing story starts checked.
                var selected = {};
                pending.missing.forEach((s) => (selected[s.id] = true));
                this.setState({ pendingBusy: false, pending: pending, selected: selected });
            },
            (error) => this.setState({ pendingBusy: false, pending: null, pendingError: error.message })
        );
    }

    toggleAddMode(e) {
        this.setState({ addMode: e.target.checked, addError: '', addResult: null });
    }

    toggleSelected(id, on) {
        var selected = Object.assign({}, this.state.selected);
        selected[id] = on;
        this.setState({ selected: selected });
    }

    selectedIds() {
        var p = this.state.pending;
        return p ? p.missing.filter((s) => this.state.selected[s.id]).map((s) => s.id) : [];
    }

    addPending() {
        var ids = this.selectedIds();
        if (!ids.length || this.state.adding) {
            return;
        }
        this.props.onWork(true);
        this.setState({ adding: true, addError: '', addResult: null });
        api.adminAddPending(this.props.location, ids).then(
            (result) => {
                this.props.onWork(false);
                this.setState({ adding: false, addResult: result });
                this.props.onDocument(result.document);
                this.loadPending();
            },
            (error) => {
                this.props.onWork(false);
                this.setState({ adding: false, addError: error.message });
            }
        );
    }

    renderAddResult() {
        var r = this.state.addResult;
        if (this.state.addError) {
            return (
                <div className="alert alert-error alert-icon">
                    <Icon name="alert" size={18} />
                    <span>{this.state.addError}</span>
                </div>
            );
        }
        if (!r) {
            return null;
        }
        var notes = r.skipped.map((s) => s.id + ': ' + s.reason).concat(r.warnings);
        return (
            <div className={'alert alert-icon ' + (r.added.length ? 'alert-ok' : 'alert-warn')}>
                <Icon name={r.added.length ? 'checkCircle' : 'alert'} size={18} />
                <div>
                    <span>
                        {r.added.length
                            ? 'Se agregaron ' + r.added.length + (r.added.length === 1 ? ' historia' : ' historias') + ' al GEIR (' +
                              r.added.map((a) => a.number + ' - ' + a.id).join(', ') + '). Revísalas en Tareas.'
                            : 'No se agregó ninguna historia.'}
                    </span>
                    {notes.length ? (
                        <ul className="warnings">
                            {notes.map((w, i) => (
                                <li key={i}>{w}</li>
                            ))}
                        </ul>
                    ) : null}
                </div>
            </div>
        );
    }

    renderPending() {
        if (!this.state.showPending) {
            return null;
        }
        if (this.state.pendingBusy) {
            return (
                <div className="progress">
                    <Icon name="loader" spin /> Buscando en los sprints del equipo las historias que no están en el GEIR…
                </div>
            );
        }
        if (this.state.pendingError) {
            return (
                <div className="alert alert-error alert-icon">
                    <Icon name="alert" size={18} />
                    <span>{this.state.pendingError}</span>
                </div>
            );
        }
        var p = this.state.pending;
        if (!p) {
            return null;
        }
        var range =
            p.sprints.length === 1 ? (
                <span>
                    el sprint <b>{p.first.sprint}</b>
                </span>
            ) : (
                <span>
                    los {p.sprints.length} sprints de <b>{p.first.sprint}</b> a <b>{p.last.sprint}</b>
                </span>
            );
        var start = p.coveredUpTo ? (
            <span>
                El último deploy del año es el <b>{p.coveredUpTo}</b> (según el nombre de su carpeta), así que se busca desde el
                siguiente hasta el sprint actual del board (<b>{p.current}</b>).{' '}
            </span>
        ) : (
            <span>
                Ninguna carpeta del año dice el sprint de un deploy, así que se busca desde el sprint de la primera historia del GEIR
                hasta el sprint actual del board (<b>{p.current}</b>).{' '}
            </span>
        );
        return (
            <div className="pending-result">
                <p className="hint">
                    <Icon name="calendar" size={13} /> {start}Se revisaron {range}. El GEIR tiene {p.inGeir}{' '}
                    {p.inGeir === 1 ? 'historia' : 'historias'}. Solo cuentan las <b>User Story</b> y los <b>IM</b> en estado <b>Closed</b> o{' '}
                    <b>Resolved</b> (sin bugs).{' '}
                    <button type="button" className="btn btn-link btn-sm" onClick={this.loadPending}>
                        <Icon name="refresh" size={13} /> Actualizar
                    </button>
                </p>
                <p className="hint">
                    <Icon name="folder" size={13} />{' '}
                    {p.others.files.length ? (
                        <span>
                            Tampoco se listan las que ya están en {p.others.files.length === 1 ? 'el otro GEIR' : 'los otros ' + p.others.files.length + ' GEIR'}{' '}
                            del año ({p.others.folder}): {p.others.files.map((f) => f.name + ' (' + (f.sprint ? 'deploy ' + f.sprint + ', ' : 'sin deploy, ') + f.tasks + (f.tasks === 1 ? ' tarea' : ' tareas') + ')').join(', ')}.
                        </span>
                    ) : (
                        <span>No se encontraron otros GEIR del año{p.others.folder ? ' en ' + p.others.folder : ''}.</span>
                    )}
                </p>
                {p.warnings.length ? (
                    <div className="alert alert-warn alert-icon">
                        <Icon name="alert" size={18} />
                        <ul className="warnings">
                            {p.warnings.map((w, i) => (
                                <li key={i}>{w}</li>
                            ))}
                        </ul>
                    </div>
                ) : null}
                {p.missing.length ? (
                    <label className="switch-row">
                        <input
                            type="checkbox"
                            className="switch"
                            checked={this.state.addMode}
                            disabled={this.state.adding}
                            onChange={this.toggleAddMode}
                        />{' '}
                        <b>Agregar al GEIR las historias que faltan</b>
                        <span className="hint"> — elige cuáles; se arman desde Azure DevOps y GitLab como al buscar un ID</span>
                    </label>
                ) : null}
                {this.renderAddResult()}
                {p.missing.length ? (
                    <div className="table-wrap">
                        <table className="data-table">
                            <thead>
                                <tr>
                                    {this.state.addMode ? (
                                        <th>
                                            <input
                                                type="checkbox"
                                                aria-label="Todas"
                                                checked={this.selectedIds().length === p.missing.length}
                                                disabled={this.state.adding}
                                                onChange={(e) => {
                                                    var on = e.target.checked;
                                                    var selected = {};
                                                    p.missing.forEach((s) => (selected[s.id] = on));
                                                    this.setState({ selected: selected });
                                                }}
                                            />
                                        </th>
                                    ) : null}
                                    <th>ID</th>
                                    <th>Historia</th>
                                    <th>Tipo</th>
                                    <th>Estado</th>
                                    <th>Sprint</th>
                                    <th>Asignada a</th>
                                </tr>
                            </thead>
                            <tbody>
                                {p.missing.map((s) => (
                                    <tr key={s.id}>
                                        {this.state.addMode ? (
                                            <td>
                                                <input
                                                    type="checkbox"
                                                    aria-label={'Agregar ' + s.id}
                                                    checked={!!this.state.selected[s.id]}
                                                    disabled={this.state.adding}
                                                    onChange={(e) => this.toggleSelected(s.id, e.target.checked)}
                                                />
                                            </td>
                                        ) : null}
                                        <td className="mono">
                                            <a href={s.editUrl} target="_blank" rel="noopener noreferrer">
                                                {s.id}
                                            </a>
                                        </td>
                                        <td>{s.title}</td>
                                        <td>{s.workItemType}</td>
                                        <td>{s.state}</td>
                                        <td>{s.sprint}</td>
                                        <td>{s.assignedTo}</td>
                                    </tr>
                                ))}
                            </tbody>
                        </table>
                        {this.state.addMode ? (
                            <div className="pending-actions">
                                <button
                                    type="button"
                                    className="btn btn-primary"
                                    disabled={this.state.adding || !this.selectedIds().length}
                                    onClick={this.addPending}
                                >
                                    {this.state.adding ? <Icon name="loader" spin /> : <Icon name="plus" size={15} />}{' '}
                                    {this.state.adding
                                        ? 'Agregando ' + this.selectedIds().length + ' al GEIR…'
                                        : 'Agregar ' + this.selectedIds().length + (this.selectedIds().length === 1 ? ' historia' : ' historias')}
                                </button>
                            </div>
                        ) : null}
                    </div>
                ) : (
                    <div className="alert alert-ok alert-icon">
                        <Icon name="checkCircle" size={18} />
                        <span>No falta ninguna historia: todas las cerradas o resueltas de esos sprints ya están en un GEIR.</span>
                    </div>
                )}
            </div>
        );
    }

    componentWillUnmount() {
        clearTimeout(this.poll);
    }

    change(name, value) {
        var patch = {};
        patch[name] = value;
        this.setState(patch, () => {
            saveDraft({
                cambio: this.state.cambio,
                geir: this.state.geir,
                sprint: this.state.sprint,
                fechaPase: this.state.fechaPase,
                requerimientos: this.state.requerimientos,
                rama: this.state.rama,
                carpeta: this.state.carpeta
            });
        });
    }

    generate(e) {
        e.preventDefault();
        if (this.state.busy || !this.props.location) {
            return;
        }
        this.props.onWork(true);
        this.setState({ busy: true, error: '', result: null });
        api.adminGenerate({
            location: this.props.location,
            cambio: this.state.cambio,
            geir: this.state.geir,
            sprint: this.state.sprint,
            fechaPase: this.state.fechaPase,
            requerimientos: this.state.requerimientos
        }).then(
            (result) => {
                this.props.onWork(false);
                this.setState({ busy: false, result: result });
                this.props.onDocument(result.document);
                if (this.state.rama.trim()) {
                    this.startBuild();
                }
            },
            (error) => {
                this.props.onWork(false);
                this.setState({ busy: false, error: error.message });
            }
        );
    }

    compile(e) {
        e.preventDefault();
        this.startBuild();
    }

    // Compilation runs on the server for minutes: start it, then follow it every 2 seconds.
    startBuild() {
        if (this.state.startingBuild || this.buildRunning() || !this.props.location || !this.state.rama.trim()) {
            return;
        }
        clearTimeout(this.poll);
        this.setState({ startingBuild: true, buildError: '', build: null });
        api.adminBuild({
            location: this.props.location,
            rama: this.state.rama.trim(),
            carpeta: this.state.carpeta.trim(),
            requerimientos: this.state.requerimientos
        }).then(
            (job) => {
                this.setState({ startingBuild: false, build: job });
                this.follow(job.id);
            },
            (error) => this.setState({ startingBuild: false, buildError: error.message })
        );
    }

    follow(id) {
        this.poll = setTimeout(() => {
            api.adminBuildStatus(id).then(
                (job) => {
                    this.setState({ build: job });
                    if (job.state === 'en cola' || job.state === 'trabajando') {
                        this.follow(id);
                    }
                },
                (error) => this.setState({ buildError: error.message })
            );
        }, 2000);
    }

    buildRunning() {
        var b = this.state.build;
        return !!b && (b.state === 'en cola' || b.state === 'trabajando');
    }

    download(name) {
        this.setState({ downloading: name });
        api.adminDownload(name).then(
            () => this.setState({ downloading: '' }),
            (error) => this.setState({ downloading: '', error: error.message })
        );
    }

    field(name, label, icon, placeholder, type) {
        return (
            <div className="field">
                <label htmlFor={'adm-' + name}>
                    <Icon name={icon} /> {label}
                </label>
                <input
                    id={'adm-' + name}
                    type={type || 'text'}
                    className={type ? '' : 'mono'}
                    placeholder={placeholder}
                    value={this.state[name]}
                    onChange={(e) => this.change(name, e.target.value)}
                />
            </div>
        );
    }

    renderResult() {
        var r = this.state.result;
        if (!r) {
            return null;
        }
        var plan = r.plan;
        var drafts = r.drafts || [];
        var inbox = drafts.filter((d) => d.saved).length;
        return (
            <div className="admin-result">
                <div className="alert alert-ok alert-icon">
                    <Icon name="checkCircle" size={18} />
                    <span>
                        Listo: {r.files.length} archivos en la carpeta del GEIR ({r.names.cambio} · {r.names.geir} · Sprint{' '}
                        {r.names.sprint})
                        {inbox ? (
                            <span>
                                {' '}y {inbox} borradores en tu Outlook (carpeta <b>Borradores</b>). Revísalos y envíalos tú.
                            </span>
                        ) : (
                            '.'
                        )}
                    </span>
                </div>

                {r.warnings.length ? (
                    <div className="alert alert-warn alert-icon">
                        <Icon name="alert" size={18} />
                        <ul className="warnings">
                            {r.warnings.map((w, i) => (
                                <li key={i}>{w}</li>
                            ))}
                        </ul>
                    </div>
                ) : null}

                <h3 className="section-title">
                    <Icon name="link" /> Requerimientos ↔ historias de usuario
                </h3>
                <div className="table-wrap">
                    <table className="data-table">
                        <thead>
                            <tr>
                                <th>Requerimiento</th>
                                <th>Historia</th>
                                <th>Descripción</th>
                                <th>Tipo</th>
                                <th>Tareas del GEIR</th>
                            </tr>
                        </thead>
                        <tbody>
                            {r.matches.map((m) => (
                                <tr key={m.requirement}>
                                    <td className="mono nowrap">{m.requirement}</td>
                                    <td className="mono">{m.storyId}</td>
                                    <td>{m.title}</td>
                                    <td className="nowrap">
                                        <span className={'badge ' + (/correcci/i.test(m.type) ? 'badge-warn' : 'badge-edit')}>{m.type}</span>
                                    </td>
                                    <td>
                                        {m.tasks.length ? (
                                            m.tasks.map((t) => (
                                                <span key={t.id} className="mini-chip" title={t.how === 'hija' ? 'Tarea hija de la historia' : 'Es la misma historia'}>
                                                    <Icon name={t.how === 'hija' ? 'git' : 'check'} size={12} />
                                                    {t.number ? '#' + t.number + ' ' : ''}
                                                    {t.id}
                                                </span>
                                            ))
                                        ) : (
                                            <span className="muted small">sin tareas</span>
                                        )}
                                    </td>
                                </tr>
                            ))}
                        </tbody>
                    </table>
                </div>

                <h3 className="section-title">
                    <Icon name="calendar" /> Plan de trabajo ({plan.totalDays} días hábiles)
                </h3>
                <p className="muted small">
                    Desde la primera historia{plan.first ? ' (' + plan.first.id + ', ' + shortDate(plan.first.date) + ')' : ''} hasta la
                    última agregada{plan.last ? ' (' + plan.last.id + ', ' + shortDate(plan.last.date) + ')' : ''}. Pase a producción:{' '}
                    <b>{shortDate(plan.release)}</b>.
                </p>
                <div className="table-wrap">
                    <table className="data-table">
                        <thead>
                            <tr>
                                <th>Actividad</th>
                                <th className="num">Días</th>
                                <th>Inicio</th>
                                <th>Fin</th>
                            </tr>
                        </thead>
                        <tbody>
                            {plan.rows.map((p) => (
                                <tr key={p.activity} className={p.days ? '' : 'row-muted'}>
                                    <td>{p.activity}</td>
                                    <td className="num">{p.days || '—'}</td>
                                    <td>{shortDate(p.start)}</td>
                                    <td>{shortDate(p.end)}</td>
                                </tr>
                            ))}
                        </tbody>
                    </table>
                </div>

                {drafts.length ? (
                    <div>
                        <h3 className="section-title">
                            <Icon name="mailDraft" /> Borradores en tu Outlook (no se envían)
                        </h3>
                        <div className="file-group">
                            {drafts.map((d) => (
                                <div key={d.subject} className="file-row">
                                    <Icon name={d.saved ? 'mail' : 'alert'} className="file-icon" />
                                    <span className="file-name" title={d.to.join('; ')}>
                                        {d.subject}
                                        {d.to.length ? <span className="muted"> · para {d.to.map(recipientName).join(', ')}</span> : null}
                                    </span>
                                    {d.saved ? (
                                        d.webLink ? (
                                            <a className="btn btn-secondary btn-sm" href={d.webLink} target="_blank" rel="noopener noreferrer">
                                                <Icon name="external" /> Abrir en Outlook
                                            </a>
                                        ) : (
                                            <span className="badge badge-edit">En Borradores</span>
                                        )
                                    ) : (
                                        <button
                                            type="button"
                                            className="btn btn-secondary btn-sm"
                                            disabled={this.state.downloading === d.file}
                                            onClick={() => this.download(d.file)}
                                        >
                                            <Icon name={this.state.downloading === d.file ? 'loader' : 'download'} spin={this.state.downloading === d.file} />
                                            .eml
                                        </button>
                                    )}
                                </div>
                            ))}
                        </div>
                    </div>
                ) : null}

                <h3 className="section-title">
                    <Icon name="folder" /> Archivos generados
                </h3>
                <div className="file-groups">
                    {KINDS.map((k) => {
                        var files = r.files.filter((f) => f.kind === k.kind);
                        if (!files.length) {
                            return null;
                        }
                        return (
                            <div key={k.kind} className="file-group">
                                <div className="file-group-title">
                                    <Icon name={k.icon} /> {k.title}
                                </div>
                                {files.map((f) => (
                                    <div key={f.name} className="file-row">
                                        <Icon name={k.kind === 'correo' ? 'mail' : 'sheet'} className="file-icon" />
                                        <span className="file-name">{f.name}</span>
                                        <span className="muted small">{size(f.size)}</span>
                                        <button
                                            type="button"
                                            className="btn btn-secondary btn-sm"
                                            disabled={this.state.downloading === f.name}
                                            onClick={() => this.download(f.name)}
                                        >
                                            <Icon name={this.state.downloading === f.name ? 'loader' : 'download'} spin={this.state.downloading === f.name} />
                                            Descargar
                                        </button>
                                    </div>
                                ))}
                            </div>
                        );
                    })}
                </div>
            </div>
        );
    }

    renderBuild() {
        var b = this.state.build;
        if (!b) {
            return null;
        }
        var running = b.state === 'en cola' || b.state === 'trabajando';
        return (
            <div className="admin-result build-result">
                <h3 className="section-title">
                    <Icon name="git" /> Compilación de <span className="mono">{b.branch}</span>
                    {b.base ? <span className="muted small"> comparada con {b.base}</span> : null}
                </h3>
                {running ? (
                    <div className="progress">
                        <Icon name="loader" spin /> {b.step}
                    </div>
                ) : b.state === 'listo' ? (
                    <div className="alert alert-ok alert-icon">
                        <Icon name="checkCircle" size={18} />
                        <span>
                            Listo: {b.files.length} archivos en <b>{b.deploy}</b>
                        </span>
                    </div>
                ) : (
                    <div className="alert alert-error alert-icon">
                        <Icon name="alert" size={18} />
                        <span>{b.error}</span>
                    </div>
                )}

                {b.warnings.length ? (
                    <div className="alert alert-warn alert-icon">
                        <Icon name="alert" size={18} />
                        <ul className="warnings">
                            {b.warnings.map((w, i) => (
                                <li key={i}>{w}</li>
                            ))}
                        </ul>
                    </div>
                ) : null}

                {b.ids && b.ids.length ? (
                    <p className="muted small">
                        Historias de la GEIR buscadas en los commits:{' '}
                        {b.ids.map((id) => (
                            <span key={id} className="mini-chip">
                                {id}
                            </span>
                        ))}
                    </p>
                ) : null}

                {b.commits.length ? (
                    <div>
                        <h3 className="section-title">
                            <Icon name="list" /> Commits de la rama: {b.commits.filter((c) => c.related.length).length} de la GEIR
                            <span className="muted small"> (de {b.commits.length}; los demás no se compilan)</span>
                        </h3>
                        <div className="table-wrap build-commits">
                            <table className="data-table">
                                <thead>
                                    <tr>
                                        <th>Commit</th>
                                        <th>Historia</th>
                                        <th>Mensaje</th>
                                        <th>Proyectos</th>
                                        <th>Autor</th>
                                        <th>Fecha</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {b.commits.map((c) => (
                                        <tr key={c.sha} className={c.related.length ? '' : 'row-muted'}>
                                            <td className="mono nowrap">{c.short}</td>
                                            <td className="mono nowrap">{c.related.length ? c.related.join(', ') : '—'}</td>
                                            <td>
                                                {c.merge ? <span className="badge">merge</span> : null} {c.title}
                                            </td>
                                            <td className="mono small">{c.projects && c.projects.length ? c.projects.join(', ') : '—'}</td>
                                            <td className="nowrap">{c.author}</td>
                                            <td className="nowrap">{shortDate(c.date)}</td>
                                        </tr>
                                    ))}
                                </tbody>
                            </table>
                        </div>
                    </div>
                ) : null}

                {b.projects.length ? (
                    <div>
                        <h3 className="section-title">
                            <Icon name="code" /> Proyectos compilados
                        </h3>
                        <div className="table-wrap">
                            <table className="data-table">
                                <thead>
                                    <tr>
                                        <th>Proyecto</th>
                                        <th>Por qué</th>
                                        <th>Comando</th>
                                        <th>Estado</th>
                                        <th>Deploy</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {b.projects.map((p) => (
                                        <tr key={p.dir + p.name}>
                                            <td>
                                                <b>{p.name}</b>
                                                <div className="muted small mono">{p.dir || '(raíz)'}</div>
                                            </td>
                                            <td className="small">{BUILD_REASON[p.reason]}</td>
                                            <td className="mono small">{p.command}</td>
                                            <td className="nowrap">
                                                <span className={'badge ' + (BUILD_BADGE[p.state] || '')}>
                                                    {p.state === 'compilando' ? <Icon name="loader" spin size={12} /> : null} {p.state}
                                                </span>
                                            </td>
                                            <td className="small mono">
                                                {p.outputs.length ? (
                                                    p.outputs.map((o) => <div key={o}>{o}</div>)
                                                ) : p.destination ? (
                                                    p.destination
                                                ) : (
                                                    <span className="muted">solo se instala</span>
                                                )}
                                            </td>
                                        </tr>
                                    ))}
                                </tbody>
                            </table>
                        </div>
                    </div>
                ) : null}

                {b.files.length ? (
                    <div>
                        <h3 className="section-title">
                            <Icon name="folder" /> Carpeta Deploy
                        </h3>
                        <div className="file-group">
                            {b.files.map((f) => (
                                <div key={f.path} className="file-row">
                                    <Icon name={f.error ? 'alert' : 'code'} className="file-icon" />
                                    <span className="file-name mono" title={f.error || f.path}>
                                        {f.path}
                                        {f.error ? <span className="muted"> · no se subió: {f.error}</span> : null}
                                    </span>
                                    {f.error ? <span className="badge badge-warn">falló</span> : <span className="muted small">{size(f.size)}</span>}
                                </div>
                            ))}
                        </div>
                    </div>
                ) : null}

                <details className="build-log" open={b.state === 'error'}>
                    <summary>Registro ({b.log.length} líneas)</summary>
                    <pre>{b.log.join('\n')}</pre>
                </details>
            </div>
        );
    }

    render() {
        var count = (this.state.requerimientos.match(REQUIREMENT) || []).length;
        var enabled = !!this.props.location;
        return (
            <section className={'panel admin-panel' + (enabled ? '' : ' panel-disabled')}>
                <div className="panel-head">
                    <span className="step step-icon">
                        <Icon name="shield" size={16} />
                    </span>
                    <div>
                        <h2>Opciones de administrador</h2>
                        <p className="muted">
                            Relaciona requerimientos con historias, completa el GEIR y prepara los documentos de aprobación y los
                            borradores de correo en tu Outlook. Ningún correo se envía.
                        </p>
                    </div>
                </div>
                <form onSubmit={this.generate}>
                    <div className="admin-grid">
                        {this.field('cambio', 'Nombre del cambio', 'hash', 'ej. CRQ12345')}
                        {this.field('geir', 'Nombre de la GEIR', 'sheet', 'ej. GEIR_XX000-20260101-000000')}
                        {this.field('sprint', 'Sprint', 'calendar', 'ej. 24-2025')}
                        {this.field('fechaPase', 'Fecha de pase (opcional)', 'clock', '', 'date')}
                    </div>
                    <div className="build-row">
                        <div className="field">
                            <label htmlFor="adm-rama">
                                <Icon name="git" /> Rama (compilar binarios para Deploy)
                            </label>
                            <input
                                id="adm-rama"
                                type="text"
                                className="mono"
                                placeholder="ej. release/CRQ12345-sprint-1"
                                value={this.state.rama}
                                onChange={(e) => this.change('rama', e.target.value)}
                            />
                        </div>
                        <button
                            type="button"
                            className="btn btn-secondary"
                            onClick={this.compile}
                            disabled={!enabled || !this.state.rama.trim() || this.state.startingBuild || this.buildRunning()}
                        >
                            <Icon
                                name={this.state.startingBuild || this.buildRunning() ? 'loader' : 'zap'}
                                spin={this.state.startingBuild || this.buildRunning()}
                            />
                            {this.buildRunning() ? 'Compilando…' : 'Compilar binarios'}
                        </button>
                    </div>
                    {this.state.folder.editable ? (
                        <div className="field">
                            <label htmlFor="adm-carpeta">
                                <Icon name="folderOpen" /> Carpeta local del repositorio
                            </label>
                            <input
                                id="adm-carpeta"
                                type="text"
                                className="mono"
                                placeholder={this.state.folder.folder || 'ej. C:\\dev\\mi-repositorio'}
                                value={this.state.carpeta}
                                onChange={(e) => this.change('carpeta', e.target.value)}
                            />
                        </div>
                    ) : null}
                    <p className="hint">
                        <Icon name="git" size={13} />{' '}
                        {this.state.carpeta.trim() ? (
                            <span>
                                Se compila en <b className="mono">{this.state.carpeta.trim()}</b> (fetch + pull de la rama).
                            </span>
                        ) : this.state.folder.folder ? (
                            <span>
                                Se compila en <b className="mono">{this.state.folder.folder}</b> (fetch + pull de la rama).
                            </span>
                        ) : (
                            <span>No se encontró una carpeta local del repositorio: se descargará de GitLab.</span>
                        )}
                    </p>
                    <p className="hint">
                        <Icon name="info" size={13} /> Lo que dejes vacío se crea como <b>TEMPORAL</b>. Sin fecha de pase se usa la de
                        "Liberación y Pase a Producción" del plan. Con una rama se hace pull, se compilan los proyectos que tocan sus
                        commits (Maven y <span className="mono">npm run buildprod</span>) y los binarios quedan en la carpeta{' '}
                        <b>Deploy</b> junto al GEIR.
                    </p>
                    <div className="field">
                        <label htmlFor="adm-requerimientos">
                            <Icon name="list" /> Requerimientos e historias de usuario
                            {count ? <span className="badge badge-edit count-badge">{count} detectados</span> : null}
                        </label>
                        <textarea
                            id="adm-requerimientos"
                            className="mono"
                            rows={6}
                            placeholder={
                                'Un requerimiento y su historia por línea, por ejemplo:\n2026-REQ-0101 100002\n2026-REQ-0102: 100001 - Botones separados en el formulario\n(o pega las filas del Excel del sprint, o un arreglo JSON)'
                            }
                            value={this.state.requerimientos}
                            onChange={(e) => this.change('requerimientos', e.target.value)}
                        />
                    </div>
                    <div className="row admin-actions">
                        <button className="btn btn-primary" type="submit" disabled={!enabled || this.state.busy || !count}>
                            <Icon name={this.state.busy ? 'loader' : 'sparkles'} spin={this.state.busy} />
                            {this.state.busy ? 'Generando…' : 'Generar documentos y borradores'}
                        </button>
                        {!enabled ? <span className="muted small">Primero abre el documento GEIR (paso 1).</span> : null}
                    </div>
                </form>
                <div className="pending-toggle">
                    <label className="switch-row">
                        <input
                            type="checkbox"
                            className="switch"
                            checked={this.state.showPending}
                            disabled={!enabled}
                            onChange={this.togglePending}
                        />
                        <span>
                            <b>Ver historias que faltan en el GEIR</b>
                            <span className="muted small">
                                {' '}
                                · las de los sprints desde el siguiente al último deploy hasta el sprint actual del board
                            </span>
                        </span>
                        {this.state.pending && this.state.showPending && !this.state.pendingBusy ? (
                            <span className="badge badge-edit count-badge">{this.state.pending.missing.length} faltan</span>
                        ) : null}
                    </label>
                    {this.renderPending()}
                </div>
                {this.state.busy ? (
                    <div className="progress">
                        <Icon name="clock" /> Relacionando historias, calculando el plan y creando los archivos…{' '}
                        <span className="elapsed">{this.props.seconds}s</span>
                    </div>
                ) : null}
                {this.state.error ? (
                    <div className="alert alert-error alert-icon">
                        <Icon name="alert" size={18} />
                        <span>{this.state.error}</span>
                    </div>
                ) : null}
                {this.renderResult()}
                {this.state.buildError ? (
                    <div className="alert alert-error alert-icon">
                        <Icon name="alert" size={18} />
                        <span>{this.state.buildError}</span>
                    </div>
                ) : null}
                {this.renderBuild()}
            </section>
        );
    }
}
