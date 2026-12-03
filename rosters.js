/* Roster display stays within each ministry's existing SharePoint access.
   Manual Leadership entries are authenticated administrator events in the Serve board. */
// Some guest accounts (e.g. a .edu account set up by another school's IT) come back from Microsoft
// with their directory name stored "Last, First Middle" instead of "First Middle Last". Flip it so
// it reads like everyone else's name everywhere it's shown (Teams roster cards, Roles & Permissions, etc).
function normalizeDisplayName(name) {
  const s = String(name || "").trim();
  const m = /^([^,]+),\s*(.+)$/.exec(s);
  return m ? `${m[2]} ${m[1]}`.replace(/\s+/g, " ").trim() : s;
}
// A handful of accounts need their displayed name corrected beyond what normalizeDisplayName can fix on
// its own (e.g. a middle name nobody wants shown). Keyed by lowercase sign-in email.
const DISPLAY_NAME_OVERRIDES = { "dbenton6@liberty.edu": "Denise Benton" };
const applyDisplayNameOverride = (email, name) => DISPLAY_NAME_OVERRIDES[lc(email)] || name;
const Rosters = {
  generation: 0, search: "", open: new Set(), data: {}, errors: {}, tasks: {}, identities: new Map(), photos: new Map(), extraEditors: {}, saving: false, profiles: {}, leadershipSettings: {}, profileDetailEvents: [], cardDetailEvents: [], aboutId: '', aboutEditing: false, aboutDraft: null, accessStates: {}, editingProfile: false, profileDraft: null, profileSaving: false, deleteKey: '', leadershipChanges: new Map(), demoLeadershipEvents: [],
  places: ["Productions", "Security", "Ushers & Altar Workers", "Worship & Arts", "Men", "Women", "Elders", "Deacons", "Production Coordinator", "Benevolence", "Shepherd’s Care", "Salvation Army", "Marriage", "Evangelism", "Young Adults", "Youth", "Children Ministry", "Young Acolytes", "Parking Lot", "Property Management", "Medical", "Prayer", "Online", "New Members", "Marketing", "Armor Bearers", "Soul Care", "Recovery", "Greeters", "Guest Services", "Servant’s Heart", "Visitors Reception"].sort((a,b) => a.localeCompare(b,'en',{sensitivity:'base'})),
  baseHubAdmins: null, hubAdminTask: null,
  async loadHubAdmins() {
    if (DEMO) return;
    if (this.hubAdminTask) return this.hubAdminTask;
    this.baseHubAdmins ||= [...CHURCH_CAL.editors];
    this.hubAdminTask = (async () => {
      try {
        const base = await Comm.list({ ...CHURCH_CAL, key: 'serve' }, 'Team Board');
        const raw = await API.all(base + '?$expand=fields($select=Title,Body,ParentId)&$top=200');
        const rows = raw.map(r => Comm.normalize(r)).filter(r => r.parent.startsWith('hub-admin:'));
        await Comm.resolveAuthors(rows);
        CHURCH_CAL.editors = this.adminSettings(rows);
      } catch (_) { /* Existing administrators remain available if settings cannot be read. */ }
    })().finally(() => { this.hubAdminTask = null; });
    return this.hubAdminTask;
  },
  adminSettings(events) {
    const base = (this.baseHubAdmins || CHURCH_CAL.editors).map(lc), current = new Set(base);
    const trusted = events.filter(r => base.includes(lc(r.email))).sort((a,b) => a.at.localeCompare(b.at) || Number(a.id) - Number(b.id));
    for (const r of trusted) try {
      const p = JSON.parse(r.text), email = lc(p.email);
      if (!email || r.parent !== 'hub-admin:' + email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) continue;
      if (p.action === 'add') current.add(email); else if (p.action === 'remove' && !base.includes(email)) current.delete(email);
    } catch (_) {}
    return [...current];
  },
  leadershipTags: {
    'shanelle.moss@therampchurch.com': 'Greeters Leader',
    'shanellemoss87@gmail.com': 'Greeters Leader',
    'ashley.stmacary@therampchurch.com': 'Production Director',
    'cassie.carter.inc@gmail.com': 'Worship & Arts Director',
    'lee.gilbert@therampchurch.com': 'Security Leader',
    'gilbertwilfred7@gmail.com': 'Security Leader',
    'tammyrambler@gmail.com': 'Ushers & Altar Workers Leader',
    'delisa.rogers@therampchurch.com': 'Ushers & Altar Workers Leader',
    'dbenton6@liberty.edu': 'Armor Bearers Leader'
  },
  leadershipAccountTags: {
    '48bd5b24-3a7e-4ded-9c9b-12eea8616241': 'Production Coordinator'
  },
  assignedLeadershipRole(p) {
    const entries=[...new Set(p.userIds || [p.userId])].map(id=>this.leadershipChanges.get(id)).filter(e=>e?.action==='add' && typeof e.role==='string');
    entries.sort((a,b)=>String(a.recordedAt || '').localeCompare(String(b.recordedAt || '')) || (a.recordOrder || 0)-(b.recordOrder || 0));
    return entries.at(-1)?.role;
  },
  directoryLeaders: [{userId:'directory:greeters:7',name:'Shanelle Moss',team:'greeters',rowId:'7',directoryOnly:true,role:'Greeters Leader'}],
  tagFor(p) {
    if (p.directoryOnly) return p.role || '';
    if (p.directoryRole) return p.directoryRole;
    const assigned=this.assignedLeadershipRole(p);
    if (assigned !== undefined) return assigned;
    for (const e of (p.emails || [p.email]).filter(Boolean).map(lc)) if (this.leadershipTags[e]) return this.leadershipTags[e];
    for (const id of (p.userIds || [p.userId])) if (this.leadershipAccountTags[id]) return this.leadershipAccountTags[id];
    return '';
  },
  isLeadershipMember() { return DEMO || !!this.data.leadership?.some(p => this.isSelf(p)); },
  /* Bishop Younger has two Microsoft accounts (pastor@therampchurch.com and
     pastor@therampchurch.org), which resolve as two separate leadership entries
     ("Bishop S.Y. Younger" and "Bishop Younger"). Hide the second display name so
     he appears once, under "Bishop S.Y. Younger" — his real roster entry. */
  hiddenLeadership: ['bishop younger'],
  /* Bishop Younger, Pastor Westgate, and Pastor Claude Gardner: on the Teams page, their own
     RCI Leadership container shows pastors only (same filtered view a non-member sees), and
     they can browse every other team's roster even though they're not on those rosters. */
  restrictedPastorEmails: ['pastor@therampchurch.com', 'pastor@therampchurch.org', 'pastor.westgate@therampchurch.com', 'claude@therampchurch.com'],
  isRestrictedPastor() { return !DEMO && !!S.me?.emails?.some(e => this.restrictedPastorEmails.includes(lc(e))); },
  canViewAllTeams() { return this.isRestrictedPastor(); },
  layout: null,
  layoutKey() { return 'rci-serve:teams-layout:' + ((S.me && S.me.emails && S.me.emails[0]) || ''); },
  getLayout() {
    if (this.layout === null) try { this.layout = localStorage.getItem(this.layoutKey()) || 'grid'; } catch (_) { this.layout = 'grid'; }
    return this.layout;
  },
  layoutToggle() {
    const v = this.getLayout();
    return `<div class="view-toggle" role="group" aria-label="Teams view">${[['grid',ICON.grid,'Photo view'],['list',ICON.list,'List view']].map(([k,ic,l]) =>
      `<button type="button" class="iconbtn ${v === k ? 'on' : ''}" data-act="teams-layout" data-view="${k}" aria-pressed="${v === k}" aria-label="${l}" title="${l}">${ic}</button>`).join('')}</div>`;
  },
  personRow(p, index, key) {
    const leader = p.ministryLeader === true;
    const leadershipTitles = {'bishop s.y. younger':'Senior Pastor','bishop younger':'Senior Pastor','pastor marvin st. macary':'Executive Pastor','pastor william westgate':'Associate Pastor','pastor claude gardner':'Associate Pastor'};
    const leaderTitle = key === 'leadership' ? leadershipTitles[lc(p.name).trim()] || 'Ministry Leader' : 'Ministry Leader';
    const roleTag = key === 'leadership' ? this.tagFor(p) : '';
    const inside = `<span class="roster-avatar" data-roster-photo="${esc(key + ':' + index)}">${esc(initials(p.name))}</span><span class="rr-info"><span class="rr-name"><b>${esc(p.name)}</b>${['productions','leadership','marriage'].includes(key) ? '' : this.star(p)}</span>${leader ? `<span class="ministry-leader-tag">${esc(leaderTitle)}</span>` : ''}${roleTag && roleTag !== leaderTitle ? `<span class="ministry-leader-tag">${esc(roleTag)}</span>` : ''}</span>`;
    const href = key !== 'leadership' ? this.ministryHref(key,p) : '';
    return `<li class="roster-row-item${leader ? ' roster-ministry-leader' : ''}">${key === 'leadership' ? `<button type="button" class="roster-row" data-act="leader-about" data-id="${esc(p.userId)}" aria-label="About ${esc(p.name)}">${inside}</button>` : href ? `<a class="roster-row" data-ministry-profile href="${esc(href)}" aria-label="About ${esc(p.name)}">${inside}</a>` : `<span class="roster-row">${inside}</span>`}</li>`;
  },
  hubAdmins() { return CHURCH_CAL.editors.map(lc); },
  isHubAdmin(p) { return (p.emails || [p.email]).filter(Boolean).some(e => this.hubAdmins().includes(lc(e))); },
  canManage() { return DEMO || !!S.me?.emails.some(e => this.hubAdmins().includes(lc(e))); },
  canManageTeam(key) {
    if (key === 'leadership') return this.canManage();
    const t = TEAMS.find(t => t.key === key);
    return !!t && (DEMO || !!S.me?.emails.some(e => [...t.editors, ...(this.extraEditors[key] || [])].map(lc).includes(lc(e))));
  },
  async ensureTeamAdmin(key) {
    const t = TEAMS.find(t => t.key === key);
    if (!t) throw new Error('Team not found.');
    if (!DEMO) await this.adminEmails(t);
    if (!this.canManageTeam(key)) throw new Error('Only this ministry’s administrators can manage its roster.');
    return t;
  },
  star(p) { return this.isHubAdmin(p) ? '<span class="roster-star" title="RCI Serve administrator" aria-label="RCI Serve administrator">★</span>' : ''; },
  unique(people) {
    const found = new Map();
    for (const p of people) {
      if (!p.name) continue;
      const key = p.userId || lc(p.email) || 'name:' + lc(p.name);
      if (!found.has(key)) found.set(key, { ...p, emails: [...new Set([...(p.emails || []), p.email].filter(Boolean).map(lc))] });
      else { const old = found.get(key); old.emails = [...new Set([...old.emails, ...(p.emails || []), p.email].filter(Boolean).map(lc))]; if (!old.photoRaw && p.photoRaw) Object.assign(old, { photoRaw: p.photoRaw, team: p.team, rowId: p.rowId }); }
    }
    return [...found.values()].sort((a,b) => a.name.localeCompare(b.name));
  },
  async identity(email) {
    email = lc(email);
    if (!this.identities.has(email)) this.identities.set(email, (async () => {
      const quoted = email.replace(/'/g, "''");
      const rows = await API.all('/users?$select=id,displayName,givenName,mail,userPrincipalName&$filter=' + encodeURIComponent(`mail eq '${quoted}' or userPrincipalName eq '${quoted}'`));
      if (rows.length !== 1) throw new Error('No single Microsoft account matches this sign-in email.');
      const u = rows[0];
      return { userId: u.id, principal: u.userPrincipalName, name: applyDisplayNameOverride(email, normalizeDisplayName(u.displayName)), first: u.givenName || '', email, emails: [email, u.mail, u.userPrincipalName].filter(Boolean).map(lc) };
    })().catch(e => { this.identities.delete(email); throw e; }));
    return this.identities.get(email);
  },
  async ministry(t) {
    const d = S.teams[t.key];
    if (!d?.accessVerified || d.error || d.noAccess || !(myTeams().some(x => x.key === t.key) || this.canViewAllTeams())) throw new Error('This ministry roster is not available for your account.');
    const meta = API.sites[t.key];
    if (!meta) throw new Error('Refresh your teams and try again.');
    const columns = (await API.g(`/sites/${meta.siteId}/lists/${meta.listId}/columns?$select=name,displayName`)).value || [];
    const leaderColumn = columns.find(c => c.displayName === 'Ministry Leader' || c.name === 'MinistryLeader');
    const fields = [...(leaderColumn ? [leaderColumn.name] : []), 'Photo', 'Birthday', 'PhoneNumber', ...(t.key === 'productions' ? ['Name'] : []), ...(t.key === 'worship' ? ['ActiveStatus'] : [])];
    const rows = await API.all(`/sites/${meta.siteId}/lists/${meta.listId}/items?$expand=fields($select=${fields.join(',')})&$top=500`);
    const byId = new Map(rows.map(r => [String(r.id), r.fields || {}]));
    return this.unique(d.items.filter(p => p.kind === 'profile' && !p.gone && p.fullName && (t.key !== 'greeters' || (lc(p.email) !== 'ashley.stmacary@therampchurch.com' && lc(p.fullName).replace(/\./g,'').trim() !== 'ashley st macary')) && (t.key !== 'worship' || lc(byId.get(p.rowId)?.ActiveStatus) !== 'non active')).map(p => ({
      name: p.fullName, email: p.email, rowId: p.rowId, team: t.key, ministryLeader: !!leaderColumn && [true,1,'1'].includes(byId.get(p.rowId)?.[leaderColumn.name]), photoRaw: byId.get(p.rowId)?.Photo || '', first: t.key === 'productions' && typeof byId.get(p.rowId)?.Name === 'string' ? byId.get(p.rowId).Name : '', birthday: (byId.get(p.rowId)?.Birthday || '').slice(0,10), phone: byId.get(p.rowId)?.PhoneNumber || ''
    })));
  },
  async adminEmails(t) {
    let extra = [];
    try {
      let siteId = API.sites[t.key]?.siteId;
      if (!siteId) siteId = (await API.g(`/sites/${CONFIG.siteHost}:${t.sitePath}?$select=id`)).id;
      const drives = await API.g(`/sites/${siteId}/drives?$select=id,name,webUrl`);
      const drive = drives.value?.find(d => /\/SiteAssets$/i.test(d.webUrl || '') || /site assets/i.test(d.name || ''))
        || await API.g(`/sites/${siteId}/lists/${encodeURIComponent('Site Assets')}/drive?$select=id`);
      const file = await API.g(`/drives/${drive.id}/root:/app/admins.json:/content`);
      if (Array.isArray(file)) extra = file.map(lc);
    } catch (_) { /* Built-in admins remain the fallback if the optional file is unavailable. */ }
    this.extraEditors[t.key] = extra;
    return [...t.editors, ...extra].map(lc);
  },
  async manual() {
    const base = await Comm.list({ ...CHURCH_CAL, key: 'serve' }, 'Team Board');
    const raw = await API.all(base + '?$expand=fields($select=Title,Body,ParentId)&$top=200');
    const records = raw.map(r => Comm.normalize(r));
    this.readProfiles(records.filter(r => r.parent.startsWith('hub-profile:')));
    const cards = records.filter(r => r.parent.startsWith('hub-card:'));
    await Comm.resolveAuthors(cards);
    this.readCards(cards);
    this.readLeadershipSettings(cards);
    const access = records.filter(r => r.parent.startsWith('hub-access:'));
    await Comm.resolveAuthors(access); this.readAccessEvents(access);
    const events = records.filter(r => r.parent.startsWith('leadership:'));
    await Comm.resolveAuthors(events);
    return this.manualPeople(events);
  },
  manualPeople(events) {
    const latest = new Map();
    const trusted = events.filter(r => this.hubAdmins().includes(lc(r.email))).sort((a,b) => a.at.localeCompare(b.at) || Number(a.id) - Number(b.id));
    for (const r of trusted) {
      try {
        const p = JSON.parse(r.text);
        if (!p.userId || r.parent !== 'leadership:' + p.userId || !p.name || (!p.email && !this.directoryLeaders.some(x => x.userId === p.userId))) continue;
        if (p.role !== undefined && (typeof p.role !== 'string' || p.role.length > 120)) continue;
        latest.set(p.userId, {...p,...(p.role !== undefined ? {role:p.role.trim().replace(/\s+/g,' ')} : {}),recordedAt:r.at,recordOrder:Number(r.id)});
      } catch (_) {}
    }
    this.leadershipChanges = latest;
    return [...latest.values()].filter(p => p.action === 'add').map(p => ({ ...p, manual: true }));
  },
  withDirectoryLeaders(people) {
    const result = [...people];
    for (const entry of this.directoryLeaders) {
      const existing = result.find(p => lc(p.name).trim() === lc(entry.name).trim());
      if (existing) {
        // Reuse an existing linked identity when one is added later.
        existing.directoryRole = entry.role;
      } else if (this.leadershipChanges.get(entry.userId)?.action !== 'remove') result.push({...entry,emails:[]});
    }
    return result;
  },
  async leadership() {
    if (DEMO) { this.manualPeople(this.demoLeadershipEvents); return this.applyProfiles(this.withDirectoryLeaders([
      { userId: S.me?.id || 'demo-self', name: S.me?.name || 'Demo Leader', email: S.me?.emails[0] || CHURCH_CAL.editors[0], emails: [...(S.me?.emails || []), CHURCH_CAL.editors[0]] },
      { userId: 'demo-other', name: 'Ministry Leader', email: 'leader@example.org' }
    ].filter(p => this.leadershipChanges.get(p.userId)?.action !== 'remove'))); }
    await this.loadHubAdmins();
    const directories = Promise.allSettled(myTeams().filter(t => S.teams[t.key]?.accessVerified && !S.teams[t.key]?.error && !S.teams[t.key]?.noAccess).map(t => this.data[t.key] ? Promise.resolve(this.data[t.key]) : this.load(t.key).then(() => this.data[t.key] || [])));
    const lists = await Promise.all(TEAMS.map(t => this.adminEmails(t)));
    const emails = [...new Set([...this.hubAdmins(), ...lists.flat()])];
    const resolved = await Promise.allSettled(emails.map(e => this.identity(e)));
    let manual = [];
    try { manual = await this.manual(); } catch (_) { this.errors.leadership = 'Additional Leadership members could not be loaded. Refresh to try again.'; }
    const missing = resolved.filter(x => x.status === 'rejected').length;
    if (missing) this.errors.leadership = 'Some administrator names could not be matched to Microsoft accounts. Refresh to try again.';
    const profiles = (await directories).filter(r => r.status === 'fulfilled').flatMap(r => r.value);
    const people = this.unique([...resolved.filter(x => x.status === 'fulfilled').map(x => x.value), ...manual]).filter(p => this.leadershipChanges.get(p.userId)?.action !== 'remove');
    for (const p of people) {
      const profile = profiles.find(profile => profile.email && (p.emails || [p.email]).includes(lc(profile.email)) && profile.photoRaw);
      if (profile) Object.assign(p, { photoRaw: profile.photoRaw, team: profile.team, rowId: profile.rowId });
      const related = profiles.filter(profile => profile.email && (p.emails || [p.email]).includes(lc(profile.email)));
      p.first = related.find(x => x.first)?.first || p.first || '';
      p.birthday = related.find(x => x.birthday)?.birthday || ''; p.phone = related.find(x => x.phone)?.phone || '';
    }
    // Identical names share one display card; their separate account identities retain all permissions.
    const display = new Map();
    for (const p of people) {
      const key = lc(p.name).trim();
      if (!display.has(key)) display.set(key, { ...p, userIds: [p.userId] });
      else { const old = display.get(key); old.userIds.push(p.userId); old.emails = [...new Set([...(old.emails || [old.email]), ...(p.emails || [p.email])])]; if (!old.photoRaw && p.photoRaw) Object.assign(old, { photoRaw: p.photoRaw, team: p.team, rowId: p.rowId }); }
    }
    return this.applyProfiles(this.withDirectoryLeaders([...display.values()]));
  },
  async load(key, refresh = false) {
    if (this.tasks[key]) return this.tasks[key];
    if (!refresh && this.data[key]) return;
    delete this.errors[key];
    const identity = S.me?.id || S.me?.emails.join("|");
    const generation = this.generation;
    const task = (async () => {
      await Promise.resolve();
      try {
        const t = TEAMS.find(t => t.key === key);
        const people = key === 'leadership' ? await this.leadership() : DEMO
          ? [{ rowId: 'demo-1', name: 'Demo Person', email: S.me.emails[0], team: key }, { rowId: 'demo-2', name: 'Team Member', email: 'member@example.org', team: key }]
          : await this.ministry(t);
        const visible = key === 'leadership' ? people.filter(p => !this.hiddenLeadership.includes(lc(p.name).trim())) : people;
        if (generation === this.generation && identity === (S.me?.id || S.me?.emails.join("|"))) this.data[key] = this.orderPeople(key, visible);
        if (key === 'leadership' && generation === this.generation && identity === (S.me?.id || S.me?.emails.join('|'))) this.syncLeadershipAccess();
      } catch (e) { if (generation === this.generation) this.errors[key] = e.message || 'Unable to load the roster.'; }
      finally { if (this.tasks[key] === task) delete this.tasks[key]; if (generation === this.generation && S.phase === 'ready' && ['teams','profile','leader-about'].includes(S.view) && !this.profileSaving) render(); }
    })();
    this.tasks[key] = task;
    return task;
  },
  invalidate() { this.generation++; this.tasks = {}; this.data = {}; this.errors = {}; },
  toggle(key) {
    if (this.open.has(key)) this.open.delete(key);
    else { this.open.add(key); void this.load(key); }
    render();
  },
  ministryHref(key,p) {
    const team = myTeams().find(t => t.key === key);
    return team && /^[1-9]\d*$/.test(String(p.rowId || '')) && (DEMO || S.teams[key]?.accessVerified) ? `${team.path}?person=${encodeURIComponent(p.rowId)}&from=serve-teams${DEMO ? '&demo' : ''}` : '';
  },
  orderPeople(key, people) {
    if (key === 'leadership') {
      if (!people.some(p => Number.isInteger(p.leadershipOrder))) return people;
      const rank = p => p.ministryLeader === true && Number.isInteger(p.leadershipOrder) ? p.leadershipOrder : Infinity;
      return [...people].sort((a,b) => rank(a) - rank(b) || a.name.localeCompare(b.name));
    }
    const priority = p => key === 'ushers' && lc(p.name).trim() === 'tammy marshall' ? 0 : p.ministryLeader === true ? 1 : 2;
    return [...people].sort((a,b) => priority(a) - priority(b) || a.name.localeCompare(b.name));
  },
  // Marriage ministry: not a serving team, so its roster is just the ministry leaders (from RCI Leadership when found, for their photos).
  marriageLeaders() {
    const lead = this.data.leadership || [];
    const find = (words, fallback) => { const p = lead.find(x => words.every(w => lc(x.name).includes(w))); return { ...(p || fallback), ministryLeader: true }; };
    return (this.data.marriage = [
      find(['marvin'], { name: 'Pastor Marvin St. Macary' }),
      find(['ashley'], { name: 'Ashley St. Macary', email: 'ashley.stmacary@therampchurch.com' })
    ]);
  },
  marriagePanel() {
    const m = (typeof MINISTRIES !== 'undefined' ? MINISTRIES : []).find(x => x.key === 'marriage');
    if (!m || !canViewMinistry(m)) return '';
    return `<h2 class="section-label" style="margin:18px 0 4px">Your Ministries</h2><section class="panel"><div class="team-heading team" style="${tvars(m)}"><div class="team-title"><a class="team-name" href="${m.path}"><span class="t-ic">${ICON[m.icon]}</span><b>${esc(m.full)}</b></a>${this.rosterToggle('marriage', m.full)}</div></div>${this.section('marriage')}</section>`;
  },
  // Auxiliary Leaders: the Leadership-roster members who carry a team-leader tag (Production Director,
  // Worship & Arts Director, etc. — see leadershipTags/tagFor), shown under their real title instead of
  // the generic "Ministry Leader" badge. Visible to every Serve user, right under RCI Leadership.
  auxPersonRow({ p, i }) {
    const title = this.tagFor(p);
    const inside = `<span class="roster-avatar" data-roster-photo="leadership:${i}">${esc(initials(p.name))}</span><span class="rr-info"><span class="rr-name"><b>${esc(p.name)}</b></span><span class="ministry-leader-tag">${esc(title)}</span></span>`;
    return `<li class="roster-row-item"><button type="button" class="roster-row" data-act="leader-about" data-id="${esc(p.userId)}" aria-label="About ${esc(p.name)}">${inside}</button></li>`;
  },
  auxPerson({ p, i }) {
    const title = this.tagFor(p);
    const inside = `<span class="roster-avatar" data-roster-photo="leadership:${i}">${esc(initials(p.name))}</span><b>${esc(p.name)}</b><span class="ministry-leader-tag">${esc(title)}</span>`;
    return `<li class="roster-person"><button class="roster-profile-link" data-act="leader-about" data-id="${esc(p.userId)}" aria-label="About ${esc(p.name)}">${inside}</button></li>`;
  },
  auxiliaryPanel() {
    if (!this.data.leadership) return '';
    const list = this.auxiliaryLeaders(), opened = this.open.has('auxiliary');
    const toggle = `<button class="roster-heading-toggle" data-act="aux-toggle" aria-label="Auxiliary Leaders team roster" aria-expanded="${opened}" aria-controls="roster-auxiliary"><span class="roster-count" aria-label="${list.length} members">${list.length}</span><span class="roster-chevron" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><path d="m6 9 6 6 6-6"/></svg></span></button>`;
    const body = !opened ? '' : `<div class="roster-content">${list.length ? (this.getLayout() === 'list' ? `<ul class="roster-rows">${list.map(x => this.auxPersonRow(x)).join('')}</ul>` : `<ul class="team-roster">${list.map(x => this.auxPerson(x)).join('')}</ul>`) : '<p class="hint">No auxiliary leaders yet.</p>'}</div>`;
    return `<section class="panel"><div class="team-heading"><div class="team-title"><span class="t-ic leadership-icon">${this.icons.auxiliary}</span><b>Auxiliary Leaders</b>${toggle}</div>${this.canManage() ? `<div class="roster-actions"><button class="iconbtn sm" data-act="leadership-add" aria-label="Add Auxiliary Leader" title="Add Auxiliary Leader">${this.icons.add}</button></div>` : ''}</div><div id="roster-auxiliary" class="roster-section" ${opened ? '' : 'hidden'}>${body}</div></section>`;
  },
  person(p, index, key) {
    const leader = p.ministryLeader === true;
    const leadershipTitles = {'bishop s.y. younger':'Senior Pastor','bishop younger':'Senior Pastor','pastor marvin st. macary':'Executive Pastor','pastor william westgate':'Associate Pastor','pastor claude gardner':'Associate Pastor'};
    const leaderTitle = key === 'leadership' ? leadershipTitles[lc(p.name).trim()] || 'Ministry Leader' : 'Ministry Leader';
    const roleTag = key === 'leadership' ? this.tagFor(p) : '';
    const inside = `<span class="roster-avatar" data-roster-photo="${esc(key + ':' + index)}">${esc(initials(p.name))}</span>${['productions','leadership','marriage'].includes(key) ? '' : this.star(p)}<b>${esc(p.name)}</b>${leader ? `<span class="ministry-leader-tag">${esc(leaderTitle)}</span>` : ''}${roleTag && roleTag !== leaderTitle ? `<span class="ministry-leader-tag">${esc(roleTag)}</span>` : ''}`;
    return `<li class="roster-person${leader ? ' roster-ministry-leader' : ''}">${key === 'leadership' ? `<button class="roster-profile-link" data-act="leader-about" data-id="${esc(p.userId)}" aria-label="About ${esc(p.name)}">${inside}</button>` : this.ministryHref(key,p) ? `<a class="roster-profile-link" data-ministry-profile href="${esc(this.ministryHref(key,p))}" aria-label="About ${esc(p.name)}">${inside}</a>` : inside}</li>`;
  },
  // Pastors (no team-leader tag) are visible to everyone; the tagged ministry/auxiliary leaders only
  // show here to Leadership members themselves — everyone else sees them instead under Auxiliary Leaders.
  visibleLeadership() {
    const people = this.data.leadership || [];
    return this.isLeadershipMember() && !this.isRestrictedPastor() ? people : people.filter(p => !this.tagFor(p));
  },
  auxiliaryLeaders() {
    return (this.data.leadership || []).map((p, i) => ({ p, i })).filter(({ p }) => !!this.tagFor(p));
  },
  count(key) {
    if (key === 'leadership') return this.data.leadership && this.visibleLeadership().length;
    if (key === 'auxiliary') return this.data.leadership && this.auxiliaryLeaders().length;
    if (key === 'marriage') return this.marriageLeaders().length;
    if (DEMO) return this.data[key]?.length ?? 2;
    return this.unique((S.teams[key]?.items || []).filter(p => p.kind === 'profile' && !p.gone && p.fullName && (key !== 'worship' || lc(p.active) !== 'non active')).map(p => ({name:p.fullName,email:p.email}))).length;
  },
  icons: {
    leadership: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"><path d="m3 6 4 4 5-6 5 6 4-4-2 14H5L3 6Z"/><path d="M6 16h12"/></svg>',
    access: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="8" cy="14.5" r="4.5"/><path d="M11 11.5 20 2.5"/><path d="M15.5 7 18 9.5"/><path d="M18.5 3.5 21 6"/></svg>',
    auxiliary: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="9" r="6"/><path d="m8 14-2 7 6-3 6 3-2-7"/></svg>',

    add: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 5v14M5 12h14"/></svg>',
    remove: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 6h18M9 6V3h6v3M5 6l1 15h12l1-15M10 10v7M14 10v7"/></svg>'
  },
  rosterToggle(key,label) {
    const n = this.count(key), opened = this.open.has(key);
    return `<button class="roster-heading-toggle" data-act="roster-toggle" data-k="${key}" aria-label="${esc(label)} team roster" aria-expanded="${opened}" aria-controls="roster-${key}"><span class="roster-count" aria-label="${n ?? 'Loading'} members">${n ?? '—'}</span><span class="roster-chevron" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><path d="m6 9 6 6 6-6"/></svg></span></button>`;
  },
  controls(key, label) {
    const manage = this.canManageTeam(key), t = TEAMS.find(t => t.key === key);
    return `<div class="roster-actions">${manage ? (key === 'leadership'
      ? `<button class="iconbtn sm" data-act="leadership-add" aria-label="Add RCI Leadership member" title="Add member">${this.icons.add}</button>`
      : `<a class="iconbtn sm" href="${t.path}?roster=add${DEMO ? '&amp;demo' : ''}" aria-label="Add ${esc(label)} member" title="Add member">${this.icons.add}</a>`) + `<button class="iconbtn sm danger" data-act="roster-delete" data-k="${key}" aria-label="Delete ${esc(label)} member" title="Delete member">${this.icons.remove}</button>` : ''}</div>`;
  },
  section(key) {
    const opened = this.open.has(key), people = key === 'leadership' ? this.data.leadership && this.visibleLeadership() : this.data[key];
    if (key === 'marriage') this.marriageLeaders();
    const verified = key === 'leadership' || key === 'marriage' || DEMO || S.teams[key]?.accessVerified;
    const loaded = verified && Array.isArray(people);
    const loading = !!this.tasks[key] || (!loaded && !this.errors[key] && (verified || S.loading));
    // When leadership is filtered down to pastors only, photos are keyed by position in the
    // *full* this.data.leadership array, so look each visible person's real index back up.
    const photoIndex = key === 'leadership' && loaded ? p => this.data.leadership.indexOf(p) : (p, i) => i;
    return `<div id="roster-${key}" class="roster-section" ${opened ? '' : 'hidden'}>${opened ? `<div class="roster-content">
      ${loading ? '<p class="hint" role="status">Loading roster…</p>' : ''}
      ${this.errors[key] ? `<p class="hint" role="alert">${esc(this.errors[key])} Use the refresh icon at the top of the app to try again.</p>` : ''}
      ${loaded && people.length ? (this.getLayout() === 'list' ? `<ul class="roster-rows">${people.map((p,i) => this.personRow(p,photoIndex(p,i),key)).join('')}</ul>` : `<ul class="team-roster">${people.map((p,i) => this.person(p,photoIndex(p,i),key)).join('')}</ul>`) : loaded && !loading && !this.errors[key] ? '<p class="hint">No team members yet.</p>' : !loading && !this.errors[key] ? '<p class="hint" role="status">Waiting for roster access to be verified…</p>' : ''}
    </div>` : ''}</div>`;
  },

  modal() {
    if (this.adding && this.canManage()) return `<div class="roster-overlay"><section class="panel roster-dialog" role="dialog" aria-modal="true" aria-labelledby="roster-dialog-title"><h2 id="roster-dialog-title">Add Leadership member</h2><form id="leadership-form" class="sec"><label for="leadership-name">Full Name</label><input id="leadership-name" type="text" name="name" maxlength="120" value="${esc(this.draftName || '')}" required autocomplete="name"><label for="leadership-email">Sign-in email</label><input id="leadership-email" type="email" name="email" value="${esc(this.draft || '')}" required autocomplete="email"><label for="leadership-role">Role tag <span class="hint">(optional)</span></label><input id="leadership-role" type="text" name="role" maxlength="120" value="${esc(this.draftRole || '')}" placeholder="For example, Production Coordinator"><p class="hint">Add a role tag to show it on their profile and include them under Auxiliary Leaders. Leadership access is set up automatically.</p><div class="acts2"><button class="btn primary" ${this.saving ? 'disabled' : ''}>${this.saving ? 'Adding…' : 'Add member'}</button><button class="btn" type="button" data-act="leadership-cancel">Cancel</button></div></form></section></div>`;
    if (!this.deleteKey || !this.canManageTeam(this.deleteKey)) return '';
    const key = this.deleteKey, label = key === 'leadership' ? 'RCI Leadership' : TEAMS.find(t => t.key === key)?.full, people = this.data[key] || [];
    return `<div class="roster-overlay"><section class="panel roster-dialog" role="dialog" aria-modal="true" aria-labelledby="roster-dialog-title"><h2 id="roster-dialog-title">Delete ${esc(label)} member</h2><form id="roster-delete-form" class="sec">
      ${this.tasks[key] ? '<p role="status">Loading roster…</p>' : ''}${this.errors[key] ? `<p role="alert">${esc(this.errors[key])}</p>` : ''}
      <label for="roster-member">Team member</label><select id="roster-member" name="member" required><option value="">Choose a member</option>${people.map(p => `<option value="${esc(key === 'leadership' ? p.userId : p.rowId)}" ${this.deleteSelection === (key === 'leadership' ? p.userId : p.rowId) ? 'selected' : ''}>${esc(p.name)}</option>`).join('')}</select>
      <p class="hint">${key === 'leadership' ? 'Removes this person from Leadership, including automatic administrator entries.' : 'Deletes this person’s directory entry. Existing schedule assignments stay in place.'} Their Microsoft account and app permissions stay the same.</p>
      <div class="acts2"><button class="btn danger" ${this.saving || !people.length ? 'disabled' : ''}>${this.saving ? 'Deleting…' : 'Delete member'}</button><button type="button" class="btn" data-act="roster-delete-cancel">Cancel</button></div></form></section></div>`;
  },
  searchGroups() {
    const query = this.search.trim().toLocaleLowerCase();
    if (!query) return [];
    const words = query.split(/\s+/);
    return [{key:'leadership',full:'RCI Leadership'}, ...myTeams()]
      .map(t => ({...t, people:(this.data[t.key] || []).map((p,index) => ({p,index})).filter(({p}) => words.every(w => p.name.toLocaleLowerCase().includes(w)))}));
  },
  searchView() {
    const groups = this.searchGroups();
    for (const g of groups) if ((g.key === 'leadership' || DEMO || S.teams[g.key]?.accessVerified) && !this.data[g.key] && !this.errors[g.key]) void this.load(g.key);
    const count = groups.reduce((n,g) => n + g.people.length,0);
    const loading = groups.some(g => this.tasks[g.key]);
    return `<div class="roster-search-results"><p class="hint" role="status">${loading ? 'Searching rosters…' : count ? `${count} matching roster ${count === 1 ? 'entry' : 'entries'}` : 'No people found. Try another name.'}</p>${count ? '<div class="panel roster-search-columns">' : ''}${groups.map(g => `${this.errors[g.key] ? `<p class="hint" role="alert">${esc(g.full)}: ${esc(this.errors[g.key])} Use the refresh icon at the top of the app to try again.</p>` : ''}${g.people.length ? `<section class="roster-search-group"><h2>${esc(g.full)}</h2><ul class="team-roster">${g.people.map(({p,index}) => this.person(p,index,g.key)).join('')}</ul></section>` : ''}`).join('')}${count ? '</div>' : ''}</div>`;
  },
  view() {
    const teams = this.canViewAllTeams() ? TEAMS : myTeams();
    if (!this.data.leadership && !this.errors.leadership){
      void this.load('leadership');
      return '<h1 class="page">Teams</h1><p class="hint" role="status">Loading teams and roster counts…</p>';
    }
    for (const t of teams) if ((DEMO || S.teams[t.key]?.accessVerified) && !this.data[t.key] && !this.errors[t.key]) void this.load(t.key);
    const teamsSorted = [...teams].sort((a,b) => a.name.localeCompare(b.name,'en',{sensitivity:'base'}));
    return `<div class="teams-page-heading"><h1 class="page">Teams</h1><div class="teams-page-heading-r">${this.layoutToggle()}<input id="roster-search" type="search" aria-label="Search people" placeholder="Search people" value="${esc(this.search)}" autocomplete="off"></div></div>${this.search.trim() ? this.searchView() : ''}<h2 class="section-label" style="margin:0 0 4px">Leadership</h2><div class="team-containers"><section class="panel leadership-panel"><div class="team-heading"><div class="team-title"><span class="t-ic leadership-icon">${this.icons.leadership}</span><b>RCI Leadership</b>${this.rosterToggle('leadership','RCI Leadership')}</div>${this.controls('leadership','RCI Leadership')}</div>${this.section('leadership')}</section>${this.auxiliaryPanel()}</div><h2 class="section-label" style="margin:18px 0 4px">${typeof isAnyPastor === 'function' && isAnyPastor() ? 'Ministries' : 'Your Teams'}</h2><div class="team-containers">
      ${teamsSorted.map(t => `<section class="panel"><div class="team-heading team" style="${tvars(t)}"><div class="team-title"><a class="team-name" href="${t.path}?home${DEMO ? '&amp;demo' : ''}"><span class="t-ic">${ICON[t.icon]}</span><b>${esc(t.name)}</b></a>${this.rosterToggle(t.key,t.full)}</div>${this.controls(t.key,t.full)}</div>${this.section(t.key)}</section>`).join('')}${this.marriagePanel()}</div>${AccessLog.teamsSection()}${this.modal()}`;
  },
  async deleteMember(key, person) {
    if (key === 'leadership') { await this.save(person, 'remove'); return; }
    const t = await this.ensureTeamAdmin(key), meta = API.sites[key];
    if (!person?.rowId || (!DEMO && !meta) || !this.data[key]?.some(p => p.rowId === person.rowId)) throw new Error('Refresh the roster before deleting a member.');
    if (!DEMO) {
      const url = `/sites/${meta.siteId}/lists/${meta.listId}/items/${encodeURIComponent(person.rowId)}`;
      const fresh = await API.g(url + '?$expand=fields');
      const normalized = normalize(t, String(fresh.id), fresh.fields || {}, {}, meta.col || {});
      if (!normalized.some(p => p.kind === 'profile' && lc(p.fullName) === lc(person.name))) throw new Error('This directory entry changed. Refresh and try again.');
      const etag = fresh.eTag || fresh['@odata.etag'];
      if (!etag) throw new Error('Unable to verify the current directory entry. Refresh and try again.');
      await API.g(url, { method: 'DELETE', headers: { 'If-Match': etag } });
    }
    S.teams[key].items = S.teams[key].items.filter(p => p.rowId !== person.rowId);
    this.data[key] = this.data[key].filter(p => p.rowId !== person.rowId);
  },
  async photo(p) {
    if (p.hubPhoto !== undefined) return p.hubPhoto || null;
    if (DEMO) return null;
    const key = [p.team, p.rowId, p.photoRaw, p.userId, p.email].join('|');
    if (!this.photos.has(key)) this.photos.set(key, (async () => {
      if (p.photoRaw && p.team) try {
        const f = typeof p.photoRaw === 'string' ? JSON.parse(p.photoRaw) : p.photoRaw;
        const t = TEAMS.find(t => t.key === p.team), meta = API.sites[p.team];
        const q = v => encodeURIComponent(String(v).replace(/'/g, "''"));
        if (f.serverRelativeUrl) return await API.spBlob(t, `GetFileByServerRelativeUrl('${q(f.serverRelativeUrl)}')/$value`);
        if (f.fileName) return await API.spBlob(t, `lists(guid'${meta.listId}')/items(${p.rowId})/AttachmentFiles('${q(f.fileName)}')/$value`);
      } catch (_) {}
      try {
        const person = p.userId ? p : await this.identity(p.email);
        const r = await API.g(`/users/${encodeURIComponent(person.userId)}/photo/$value`, { raw: true });
        return URL.createObjectURL(await r.blob());
      } catch (_) { return null; }
    })());
    return this.photos.get(key);
  },
  loadTeamRoles() {
    if (DEMO || this.rolesLoaded) return;
    this.rolesLoaded = true;
    void Promise.all(myTeams().map(t => this.adminEmails(t))).then(() => {
      if (S.phase === 'ready' && S.view === 'teams' && !this.saving && !document.activeElement?.closest('input,select,textarea')) render();
    });
  },
  hydrate() {
    this.loadTeamRoles();
    document.querySelectorAll('[data-roster-photo]').forEach(async el => {
      const [key, index] = el.dataset.rosterPhoto.split(':');
      const p = this.data[key]?.[Number(index)]; if (!p) return;
      // Pastors (PASTOR_EMAILS) show their Pastors-roster photo here too, same as their own About
      // page — see pastorRoleFor / API.pastorPhoto in index.html.
      const pastorRole = key === 'leadership' ? pastorRoleFor(p.email) : null;
      const prow = pastorRole ? (API.pastorsCache || await API.loadPastors())[pastorRole] : null;
      const url = prow ? await API.pastorPhoto(prow) : await this.photo(p);
      if (!url || !el.isConnected) return;
      const img = document.createElement('img'); img.src = url; img.alt = ''; el.replaceChildren(img);
    });
  },
  async leadershipAccessToken(interactive = false) {
    const request = {scopes:[`https://${CONFIG.siteHost}/AllSites.FullControl`],account:API.account};
    try { return (await API.msal.acquireTokenSilent(request)).accessToken; }
    catch(e) {
      if (!interactive) throw new Error('Open a Leadership profile and select Check Access as a SharePoint site owner to authorize calendar access setup.');
      return (await API.msal.acquireTokenPopup(request)).accessToken;
    }
  },
  async servePermissionRequest(path, token, body) {
    const response = await fetch('https://'+CONFIG.siteHost+CHURCH_CAL.sitePath+'/_api/web/'+path,{
      method:body ? 'POST' : 'GET', headers:{Authorization:'Bearer '+token,Accept:'application/json;odata=nometadata',...(body ? {'Content-Type':'application/json;odata=verbose'} : {})},
      ...(body ? {body:JSON.stringify(body)} : {})
    });
    const raw = response.status === 204 ? null : await response.json().catch(()=>null);
    if (!response.ok) throw new Error(raw?.error?.message?.value || raw?.error?.message || 'Microsoft could not update RCI Serve Members ('+response.status+').');
    return raw?.d || raw;
  },
  async ensureLeadershipAccess(person, interactive = false) {
    if (person.directoryOnly) throw new Error('Add their sign-in email before setting up account access.');
    if (!this.canManage()) throw new Error('Only RCI Serve administrators can set up Leadership calendar access.');
    if (DEMO) return;
    const actor=S.me?.id || S.me?.emails.join('|'), generation=this.generation;
    const guard=()=>{if(!this.canManage() || generation!==this.generation || actor!==(S.me?.id || S.me?.emails.join('|'))) throw new Error('The signed-in account changed. Try again.');};
    const ids=[...new Set(person.userIds || [person.userId])];
    if (!ids.length || ids.some(id=>!id)) throw new Error('A Microsoft account is required for Leadership access.');
    const token=await this.leadershipAccessToken(interactive);
    guard();
    const group=await this.servePermissionRequest("sitegroups/getbyname('RCI Serve Members')?$select=Id,Title",token);
    if (!Number.isInteger(group?.Id) || group.Title!=='RCI Serve Members') throw new Error('The RCI Serve Members SharePoint group was not found.');
    const base=await Comm.list({...CHURCH_CAL,key:'serve'},'Team Board');
    const board=Comm.lists.serve?.board || base.match(/\/lists\/([^/]+)\/items/)?.[1];
    const calendar=(await API.churchMeta()).listId;
    const lists=[board,calendar];
    if(lists.some(id=>!/^[a-f0-9-]{36}$/i.test(id || ''))) throw new Error('The RCI Serve board or Church Calendar could not be identified.');
    for(const id of ids) {
      guard();
      const account=await API.g('/users/'+encodeURIComponent(id)+'?$select=id,userPrincipalName');
      if(account.id!==id || !account.userPrincipalName) throw new Error('Microsoft could not confirm the Leadership account.');
      const login='i:0#.f|membership|'+account.userPrincipalName;
      const query="?@u="+encodeURIComponent("'"+login.replace(/'/g,"''")+"'");
      const present=async()=>{const users=await this.servePermissionRequest('sitegroups('+group.Id+')/users?$select=Id,LoginName',token);return (users.value || users.results || []).some(u=>lc(u.LoginName)===lc(login));};
      if(!await present()) {
        guard();
        const user=await this.servePermissionRequest('ensureuser',token,{logonName:login});
        if(lc(user?.LoginName)!==lc(login)) throw new Error('SharePoint resolved a different account. Access was not granted.');
        guard();
        await this.servePermissionRequest('sitegroups('+group.Id+')/users',token,{__metadata:{type:'SP.User'},LoginName:login});
        if(!await present()) throw new Error('Microsoft has not confirmed RCI Serve Members membership yet. Try Check Access again.');
      }
      for(const listId of lists) {
        const raw=await this.servePermissionRequest("lists(guid'"+listId+"')/getusereffectivepermissions(@u)"+query,token);
        const permissions=raw?.GetUserEffectivePermissions || raw?.getUserEffectivePermissions || raw;
        if(permissions?.Low===undefined || (BigInt(permissions.Low)&1n)!==1n) throw new Error('RCI Serve Members membership is confirmed, but calendar or board access is not available yet. Check the list permissions and try again.');
      }
    }
    guard();
  },
  syncLeadershipAccess() {
    if(DEMO || !this.canManage() || this.leadershipAccessTask) return;
    const generation=this.generation, people=[...(this.data.leadership || [])];
    const task=(async()=>{
      for(const person of people) {
        if (person.directoryOnly) continue;
        if(generation!==this.generation || !this.canManage()) break;
        try {
          await this.ensureLeadershipAccess(person);
          const state={status:'verified',label:'Access verified',detail:'RCI Serve Members membership and Church Calendar access are confirmed.'};
          if(this.accessStates[person.userId]?.status!=='verified' || !this.accessStates[person.userId]?.saved) this.accessStates[person.userId]=await this.saveAccessState(person,state);
        } catch(e) {
          if(generation!==this.generation) break;
          this.accessStates[person.userId]={status:'needs-attention',label:'Access needs attention',detail:e.message,saved:false};
        }
      }
      if(generation===this.generation && S.phase==='ready') render();
    })().finally(()=>{if(this.leadershipAccessTask===task) this.leadershipAccessTask=null;});
    this.leadershipAccessTask=task;
  },
  // Manual retry for the "Has Access to RCI Serve" section on the Teams page. Unlike syncLeadershipAccess
  // (silent, runs automatically after every Leadership load), this runs from a real button click, so it's
  // allowed to pop the Microsoft consent dialog the first time a FullControl token is needed.
  recheckingAccess: false,
  async recheckAccess() {
    if (this.recheckingAccess || DEMO) return;
    if (!this.canManage()) { toast('Only RCI Serve administrators can do this.', true); return; }
    this.recheckingAccess = true; render();
    const people = [...(this.data.leadership || [])];
    let failed = 0;
    for (const person of people) {
      if (person.directoryOnly) continue;
      try {
        await this.ensureLeadershipAccess(person, true);
        const state = {status:'verified',label:'Access verified',detail:'RCI Serve Members membership and Church Calendar access are confirmed.'};
        this.accessStates[person.userId] = await this.saveAccessState(person, state);
      } catch (e) {
        failed++;
        this.accessStates[person.userId] = {status:'needs-attention',label:'Access needs attention',detail:e.message,saved:false};
      }
    }
    this.recheckingAccess = false;
    toast(failed ? `Checked everyone. ${failed} ${failed === 1 ? 'person needs' : 'people need'} attention — see their profile for details.` : 'Everyone on RCI Leadership has access.', !!failed);
    render();
  },
  async save(person, action) {
    if (!this.canManage()) throw new Error('Only RCI Serve administrators can change Leadership members.');
    const role=person.role === undefined ? this.tagFor(person) : person.role;
    if (typeof role !== 'string' || role.length > 120) throw new Error('Enter a role or title of up to 120 characters.');
    if (action === 'add' && !DEMO) await this.ensureLeadershipAccess(person, true);
    const ids = [...new Set(person.userIds || [person.userId])];
    if (!ids.length || ids.some(id => !id)) throw new Error('Refresh the roster and try again.');
    for (const userId of ids) {
      const entry = { userId, name: person.name, email: person.email, action, ...(action==='add' ? {role:role.trim().replace(/\s+/g,' ')} : {}) };
      if (DEMO) this.demoLeadershipEvents.push({ id: String(this.demoLeadershipEvents.length + 1), email: this.hubAdmins()[0], parent: 'leadership:' + userId, text: JSON.stringify(entry), at: new Date().toISOString() });
      else {
        const base = await Comm.list({ ...CHURCH_CAL, key: 'serve' }, 'Team Board');
        await API.g(base, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ fields: { Title: 'Leadership roster', ParentId: 'leadership:' + userId, Body: JSON.stringify(entry) } }) });
      }
    }
    await this.load('leadership', true);
  },
  readProfiles(events) {
    const profiles = {}; this.profileDetailEvents = [];
    for (const r of [...events].sort((a,b) => a.at.localeCompare(b.at) || Number(a.id)-Number(b.id))) try {
      const p = JSON.parse(r.text);
      if (!p.userId || r.authorId !== p.userId || r.parent !== 'hub-profile:' + p.userId || typeof p.name !== 'string' || !p.name.trim() || p.name.length > 120) continue;
      if (p.photo !== undefined && p.photo !== null && (typeof p.photo !== 'string' || p.photo.length > 40000 || !/^data:image\/jpeg;base64,[A-Za-z0-9+/]+=*$/.test(p.photo))) continue;
      const details = this.cleanDetails(p); this.profileDetailEvents.push({userId:p.userId,...details,at:r.at,order:Number(r.id)});
      profiles[p.userId] = { userId:p.userId, name:p.name.trim(), ...(p.photo !== undefined ? {photo:p.photo} : {}), at:r.at };
    } catch (_) {}
    this.profiles = profiles;
    return profiles;
  },
  readLeadershipSettings(events) {
    const settings = {};
    for (const r of [...events].sort((a,b) => a.at.localeCompare(b.at) || Number(a.id)-Number(b.id))) try {
      if (!this.hubAdmins().includes(lc(r.email))) continue;
      const p = JSON.parse(r.text);
      if (p.type !== 'leadership-settings' || !p.userId || r.parent !== 'hub-card:' + p.userId || typeof p.ministryLeader !== 'boolean') continue;
      if (p.order !== undefined && (!Number.isInteger(p.order) || p.order < 1 || p.order > 1000)) continue;
      if (p.displayName !== undefined && (typeof p.displayName !== 'string' || !p.displayName.trim() || p.displayName.length > 120)) continue;
      settings[p.userId] = {ministryLeader:p.ministryLeader, ...(p.order !== undefined ? {order:p.order} : {}), ...(p.displayName !== undefined ? {displayName:p.displayName.trim()} : {}),at:r.at,id:Number(r.id)};
    } catch (_) {}
    this.leadershipSettings = settings;
    return settings;
  },
  leadershipSetting(p) {
    return [...new Set(p.userIds || [p.userId])].map(id => this.leadershipSettings[id]).filter(Boolean).sort((a,b) => a.at.localeCompare(b.at) || a.id-b.id).at(-1);
  },
  applyProfiles(people) {
    return people.map(p => {
      const settings = [...new Set(p.userIds || [p.userId])].map(id => this.profiles[id]).filter(Boolean).sort((a,b) => a.at.localeCompare(b.at)).at(-1);
      const updated = settings ? {...p,name:settings.name,...(settings.photo !== undefined ? {hubPhoto:settings.photo} : {})} : p;
      const leadership = this.leadershipSetting(updated);
      const result = {...updated,...this.detailsFor(updated)};
      return leadership ? {...result,ministryLeader:leadership.ministryLeader,leadershipOrder:leadership.ministryLeader ? leadership.order : undefined,...(leadership.displayName ? {name:leadership.displayName} : {})} : result;
    });
  },
  canEditProfile() {
    return this.canManage() || !!this.data.leadership?.some(p => p.userId === S.me?.id || p.userIds?.includes(S.me?.id) || (p.emails || [p.email]).some(e => S.me?.emails.includes(lc(e))));
  },
  ownProfile() {
    const person = this.data.leadership?.find(p => this.isSelf(p)) || {userId:S.me?.id,name:S.me?.name,emails:S.me?.emails};
    const stored = this.editingProfile ? this.profileDraft : this.profiles[S.me?.id];
    return {...this.detailsFor(person),...(stored || {}),name:this.leadershipSetting(person)?.displayName || stored?.name || person.name || S.me?.name || '',photo:stored && Object.prototype.hasOwnProperty.call(stored,'photo') ? stored.photo || '' : S.photo};
  },
  profileEditor() {
    if (!this.canEditProfile()) return '<p class="hint">Your ministry profile is edited in that team’s app.</p>';
    if (!this.editingProfile) return '';
    return `<form id="hub-profile-form" class="panel sec hub-profile-editor"><label for="hub-profile-name">Display name</label><input id="hub-profile-name" name="name" maxlength="120" required value="${esc(this.profileDraft?.name || '')}">${this.detailsFields(this.profileDraft || {})}<h2 class="section-label">Places I Serve</h2>${this.placesFields(this.profileDraft?.places || [])}<p class="hint">Serving areas do not change app access.</p><p class="hint">Your profile appears on the RCI Leadership roster.</p><div class="acts2"><button class="btn" type="button" data-act="hub-profile-photo-remove">Remove photo</button><button class="btn primary" ${this.profileSaving ? 'disabled' : ''}>${this.profileSaving ? 'Saving…' : 'Save profile'}</button><button class="btn" type="button" data-act="hub-profile-cancel">Cancel</button></div></form>`;
  },
  editProfile() {
    if (!this.canEditProfile()) return;
    this.profileDraft = {...this.detailsFor(this.data.leadership?.find(p => this.isSelf(p)) || {userId:S.me?.id,name:S.me?.name,emails:S.me?.emails}),name:this.ownProfile().name,...(this.profiles[S.me?.id]?.photo !== undefined ? {photo:this.profiles[S.me.id].photo} : {})};
    this.editingProfile = true; render();
  },
  async saveProfile(name) {
    if (!this.canEditProfile() || !S.me?.id) throw new Error('Leadership members can edit only their own profile.');
    name = String(name || '').trim();
    if (!name || name.length > 120) throw new Error('Enter a name up to 120 characters.');
    const p = {userId:S.me.id,name,...this.cleanDetails(this.profileDraft || {}),...(this.profileDraft?.photo !== undefined ? {photo:this.profileDraft.photo} : {})};
    if (p.photo !== undefined && p.photo !== null && (p.photo.length > 40000 || !/^data:image\/jpeg;base64,[A-Za-z0-9+/]+=*$/.test(p.photo))) throw new Error('Choose a smaller profile photo.');
    if (!DEMO){
      const base = await Comm.list({...CHURCH_CAL,key:'serve'},'Team Board');
      await API.g(base,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fields:{Title:'Leadership profile',ParentId:'hub-profile:'+S.me.id,Body:JSON.stringify(p)}})});
    }
    const at = new Date().toISOString();
    this.profiles[S.me.id] = {...p,at}; this.profileDetailEvents.push({userId:S.me.id,...this.cleanDetails(p),at,order:Date.now()});
    if (this.data.leadership) this.data.leadership = this.applyProfiles(this.data.leadership);
    this.editingProfile = false; this.profileDraft = null;
  },
  async choosePhoto(file) {
    if (!this.canEditProfile() || !this.editingProfile || !file) return;
    if (!file.type.startsWith('image/')) throw new Error('Choose an image file.');
    const url = URL.createObjectURL(file);
    try {
      const img = new Image(); img.src = url; await img.decode();
      const canvas = document.createElement('canvas'); canvas.width = 256; canvas.height = 256;
      const size = Math.min(img.naturalWidth,img.naturalHeight); if (!size) throw new Error('Unable to open this photo.');
      canvas.getContext('2d').drawImage(img,(img.naturalWidth-size)/2,(img.naturalHeight-size)/2,size,size,0,0,256,256);
      let photo = canvas.toDataURL('image/jpeg',.8);
      if (photo.length > 40000) photo = canvas.toDataURL('image/jpeg',.5);
      if (photo.length > 40000) throw new Error('Choose a smaller photo.');
      this.profileDraft.photo = photo; render();
    } finally { URL.revokeObjectURL(url); }
  },
  readCards(events) {
    this.cardDetailEvents = events.flatMap(r => { try { const p = JSON.parse(r.text), details = this.cleanDetails(p); return p.userId && r.parent === 'hub-card:' + p.userId && (r.authorId === p.userId || this.hubAdmins().includes(lc(r.email))) ? [{userId:p.userId,...details,at:r.at,order:Number(r.id)}] : []; } catch (_) { return []; } });
    return this.cardDetailEvents;
  },
  cleanDetails(p) {
    const out = {};
    for (const [key,max] of [['first',100],['phone',60]]) if (p[key] !== undefined) {
      if (typeof p[key] !== 'string' || p[key].length > max) throw new Error('Invalid profile details.'); out[key] = p[key].trim();
    }
    if (p.birthday !== undefined) {
      if (typeof p.birthday !== 'string' || p.birthday && (!/^\d{4}-\d{2}-\d{2}$/.test(p.birthday) || new Date(p.birthday+'T12:00:00Z').toISOString().slice(0,10) !== p.birthday)) throw new Error('Enter a valid birthday.');
      out.birthday = p.birthday;
    }
    if (p.places !== undefined) {
      if (!Array.isArray(p.places) || p.places.some(x => !this.places.includes(x))) throw new Error('Choose a serving area from the list.');
      out.places = this.places.filter(x => p.places.includes(x));
    }
    return out;
  },
  isSelf(p) { return !!S.me && (p.userId === S.me.id || p.userIds?.includes(S.me.id) || (p.emails || [p.email]).filter(Boolean).some(e => S.me.emails.includes(lc(e)))); },
  canEditAbout(p) { return this.canManage() || this.isSelf(p); },
  detailsFor(p) {
    const ids = p.userIds || [p.userId];
    const inferred = TEAMS.filter(t => (S.teams[t.key]?.items || []).some(i => i.kind === 'profile' && !i.gone && i.email && (p.emails || [p.email]).filter(Boolean).map(lc).includes(lc(i.email)))).map(t => t.key === 'ushers' ? 'Ushers & Altar Workers' : t.name);
    const rolePlace=this.places.find(x=>lc(x)===lc(this.tagFor(p)));
    const defaultPlaces=[...new Set([...(p.places || this.places.filter(x => inferred.includes(x))),...(rolePlace ? [rolePlace] : [])])];
    const out = {first:p.first || (p.name || '').split(/\s+/)[0] || '',birthday:p.birthday || '',phone:p.phone || '',places:defaultPlaces};
    for (const e of [...this.profileDetailEvents,...this.cardDetailEvents].filter(e => ids.includes(e.userId)).sort((a,b) => a.at.localeCompare(b.at) || a.order-b.order)) Object.assign(out,this.cleanDetails(e));
    return out;
  },
  detailsFields(d) {
    return `<label for="hub-first">First Name</label><input id="hub-first" name="first" maxlength="100" value="${esc(d.first || '')}"><label for="hub-birthday">Birthday</label><input id="hub-birthday" name="birthday" type="date" value="${esc(d.birthday || '')}"><label for="hub-phone">Phone Number</label><input id="hub-phone" name="phone" type="tel" maxlength="60" value="${esc(d.phone || '')}">`;
  },
  placesFields(selected) {
    return `<div class="checklist">${this.places.map(x => `<label class="serve-opt"><input type="checkbox" name="place" value="${esc(x)}" ${selected.includes(x) ? 'checked' : ''}><span>${esc(x)}</span></label>`).join('')}</div>`;
  },
  openAbout(id) {
    if (!this.data.leadership?.some(p => p.userId === id)) return;
    this.aboutId = id; this.aboutEditing = false; this.placesDraft = null; S.view = 'leader-about';
    try { sessionStorage.setItem('rci-serve:view',S.view); sessionStorage.setItem('rci-serve:about:'+(S.me?.id || ''),id); } catch (_) {}
    render(); window.scrollTo(0,0);
  },
  aboutPerson() {
    if (!this.aboutId) try { this.aboutId = sessionStorage.getItem('rci-serve:about:'+(S.me?.id || '')) || ''; } catch (_) {}
    return this.data.leadership?.find(p => p.userId === this.aboutId);
  },
  readAccessEvents(events) {
    const latest = new Map();
    for (const r of [...events].sort((a,b) => a.at.localeCompare(b.at) || Number(a.id)-Number(b.id))) try {
      const p=JSON.parse(r.text);
      if (!p.userId || r.parent !== 'hub-access:'+p.userId || !this.hubAdmins().includes(lc(r.email)) || !['verified','needs-attention','not-verified'].includes(p.status) || !Number.isFinite(Date.parse(p.checkedAt)) || p.scope !== 'serve-board-and-calendar-v1') continue;
      latest.set(p.userId,{status:p.status,saved:true,checkedAt:p.checkedAt,label:p.status === 'verified' ? 'Access verified' : p.status === 'needs-attention' ? 'Access needs attention' : 'Access not verified',detail:p.status === 'verified' ? 'Microsoft access was verified and saved.' : 'Recheck Microsoft access before completing setup.'});
    } catch (_) {}
    for (const [id,state] of latest) if (!this.accessStates[id]?.busy) this.accessStates[id]=state;
    return latest;
  },
  async saveAccessState(p,state) {
    if (!this.canManage()) throw new Error('Only RCI Serve administrators can save access verification.');
    if (!p?.userId || !['verified','needs-attention','not-verified'].includes(state.status)) throw new Error('A valid person and access result are required.');
    const checkedAt=new Date().toISOString(), data={userId:p.userId,status:state.status,checkedAt,scope:'serve-board-and-calendar-v1'};
    if (!DEMO) {
      const base=await Comm.list({...CHURCH_CAL,key:'serve'},'Team Board');
      const created=await API.g(base,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fields:{Title:'Leadership access verification',ParentId:'hub-access:'+p.userId,Body:JSON.stringify(data)}})});
      if (!created?.id) throw new Error('SharePoint did not confirm that the verification was saved.');
    }
    return {...state,saved:true,checkedAt};
  },
  async shareApp() {
    if (!this.canManage()) return;
    const url=location.origin+'/?install';
    const text='Add RCI Serve to your phone: open this link in Safari (iPhone) or Chrome (Android), then choose Add to Home Screen or Install app. Sign in with the email your team leader has for you.';
    try { if(navigator.share){await navigator.share({title:'RCI Serve',text,url});return;} } catch(e){if(e?.name==='AbortError')return;}
    try { await navigator.clipboard.writeText(text+'\n'+url); toast('Link copied. Paste it into a text or email.'); } catch(_){prompt('Copy this RCI Serve link:',url);}
  },
  // The per-person Access Status / Check Access box was retired in favor of one consolidated
  // "Has Access to RCI Serve" list on the Teams page (see AccessLog.teamsSection). This keeps just
  // the Manage Access / Share App actions that still make sense on a specific person's page.
  accessPanel(p) {
    if (!this.canManage()) return '';
    if (p.directoryOnly) return '<section class="panel sec"><p class="hint">Sign-in email has not been added yet.</p></section>';
    return `<section class="panel sec access-box" aria-label="Access actions"><div class="acts2"><a class="btn" href="https://${CONFIG.siteHost}${CHURCH_CAL.sitePath}/_layouts/15/user.aspx" target="_blank" rel="noopener">Manage Access</a><button class="btn share-app" data-act="leader-share-app"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 16V3m-5 5 5-5 5 5M5 13v7h14v-7"/></svg>Share App</button></div></section>`;
  },
  async checkAccess(p) {
    if (!this.canManage() || !p) return;
    const actor=S.me?.id || S.me?.emails.join('|');
    const sameActor=()=>actor===(S.me?.id || S.me?.emails.join('|'));
    this.accessStates[p.userId] = {busy:true,label:'Checking access',detail:'Checking Microsoft permissions…'}; render();
    try {
      if (DEMO) this.accessStates[p.userId] = {status:'verified',label:'Access verified',detail:'Demo access only. No Microsoft permissions were changed.'};
      else {
        await this.ensureLeadershipAccess(p, true);
        const person = await this.identity(p.email), token = await API.spToken(); if (!token) throw new Error('Microsoft access could not be checked.');
        const board = Comm.lists.serve.board, calendar = (await API.churchMeta()).listId;
        const login = "i:0#.f|membership|"+person.principal;
        const q = '?@u='+encodeURIComponent("'"+login.replace(/'/g,"''")+"'");
        const read = async id => { const r = await fetch('https://'+CONFIG.siteHost+CHURCH_CAL.sitePath+"/_api/web/lists(guid'"+id+"')/getusereffectivepermissions(@u)"+q,{headers:{Authorization:'Bearer '+token,Accept:'application/json;odata=nometadata'}}); if (!r.ok) throw new Error('Microsoft did not return the access status.'); const raw = await r.json(); const value = raw.GetUserEffectivePermissions || raw.d?.GetUserEffectivePermissions || raw; if (value.Low === undefined) throw new Error('Microsoft returned an unknown access status.'); return (BigInt(value.Low)&1n) === 1n; };
        const [boardRead,calendarRead] = await Promise.all([read(board),read(calendar)]);
        this.accessStates[p.userId] = boardRead && calendarRead ? {status:'verified',label:'Access verified',detail:'Microsoft confirmed access to the RCI Serve board and Church Calendar.'} : {status:'needs-attention',label:'Access needs attention',detail:'Microsoft has not confirmed access to '+[!boardRead && 'the RCI Serve board',!calendarRead && 'Church Calendar'].filter(Boolean).join(' and ')+'.'};
      }
      if(!sameActor()) throw new Error('The signed-in account changed. Check access again.');
      try { this.accessStates[p.userId]=await this.saveAccessState(p,this.accessStates[p.userId]); } catch(e) { this.accessStates[p.userId]={...this.accessStates[p.userId],saved:false,detail:'Microsoft access was checked, but the result could not be saved to SharePoint. Please try again.'}; }
    } catch(e) { this.accessStates[p.userId] = {status:'not-verified',saved:false,label:'Access not verified',detail:e.message || 'Unable to check Microsoft access. Try again.'}; }
    if (S.view === 'leader-about' && this.aboutId === p.userId) render();
  },
  aboutView() {
    if (!this.data.leadership && !this.errors.leadership) { void this.load('leadership'); return '<p role="status">Loading Leadership profile…</p>'; }
    const p = this.aboutPerson(), back = '<button class="back" data-act="leader-about-back">‹ Back</button>';
    if (!p) return back+'<div class="empty">This person is not on the Leadership roster.</div>';
    const d = this.detailsFor(p), index = this.data.leadership.indexOf(p), canEdit = this.canEditAbout(p);
    const bd = d.birthday ? new Date(d.birthday+'T12:00:00').toLocaleDateString(undefined,{month:'long',day:'numeric'}) : '—';
    const upcoming = TEAMS.flatMap(t => S.teams[t.key]?.accessVerified ? (S.teams[t.key].items || []).filter(i => i.kind === 'assign' && i.confirmed && i.date >= todayKey() && i.email && (p.emails || [p.email]).map(lc).includes(lc(i.email))).map(i => ({...i,teamName:t.name})) : []).sort((a,b) => a.date.localeCompare(b.date)).slice(0,3);
    /* Pastors (PASTOR_EMAILS) show their Pastors-roster photo here instead of a normal roster
       photo, and get a Change Photo control — editable only by themself or Ashley. See
       pastorRoleFor / API.pastorPhoto / API.uploadPastorPhoto in index.html. */
    const pastorRole = pastorRoleFor(p.email);
    if (pastorRole && !API.pastorsCache) Promise.resolve(API.loadPastors()).then(() => { if (S.view === 'leader-about') render(); });
    const prow = pastorRole ? API.pastorsCache?.[pastorRole] : null;
    const mineEmails = (S.me?.emails || []).map(lc);
    const canEditPastorPhoto = !!pastorRole && (mineEmails.includes(lc(ASHLEY_EMAIL)) || this.isSelf(p));
    return `<div class="page-h">${back}<h1>About ${esc(d.first || p.name.split(' ')[0])}</h1></div>
      <section class="panel profile-hero"><span class="profile-avatar-wrap">${pastorRole ? `<span class="av upic" data-pastor="${esc(pastorRole)}" aria-hidden="true">${esc(initials(p.name))}</span>` : `<span class="av" data-roster-photo="leadership:${index}">${esc(initials(p.name))}</span>`}${this.star(p)}</span><h2>${esc(p.name)}</h2>${this.tagFor(p) ? `<span class="pill admin-tag">${esc(this.tagFor(p))}</span>` : ''}${this.isHubAdmin(p) ? '<span class="pill admin-tag">★ Admin</span>' : ''}${canEditPastorPhoto && prow ? `<label class="btn" for="pastor-photo-${esc(prow.rowId)}">${S.pastorPhotoBusy === prow.rowId ? 'Uploading…' : 'Change Photo'}</label><input id="pastor-photo-${esc(prow.rowId)}" type="file" accept="image/*" data-pastor-row="${esc(pastorRole)}" hidden>` : ''}${p.email && !this.isSelf(p) ? `<a class="btn" href="mailto:${esc(p.email)}">Email Me</a>` : ''}</section>
      ${this.accessPanel(p)}
      ${this.aboutEditing && canEdit ? `<form id="leader-info-form" class="panel sec about-edit"><h2 class="section-label">Edit ${esc(d.first || p.name)}’s Info</h2>${this.detailsFields(this.aboutDraft || d)}<label>Email</label><input value="${esc(p.email || '')}" disabled><span class="hint">Linked to their sign-in, so it cannot be changed here.</span><div class="acts2"><button class="btn primary" ${this.saving ? 'disabled' : ''}>Save</button><button type="button" class="btn" data-act="leader-info-cancel">Cancel</button></div></form>` : ''}
      <section class="panel info-card">${canEdit && !this.aboutEditing ? `<button class="iconbtn card-edit" data-act="leader-info-edit" aria-label="Edit ${esc(p.name)}'s info" title="Edit">✎</button>` : ''}<dl class="kv"><dt>First Name</dt><dd>${esc(d.first || '—')}</dd><dt>Birthday</dt><dd>${esc(bd)}</dd><dt>Email</dt><dd>${p.email ? `<a href="mailto:${esc(p.email)}">${esc(p.email)}</a>` : '—'}</dd><dt>Phone</dt><dd>${d.phone ? `<a href="tel:${esc(d.phone.replace(/[^\d+]/g,''))}">${esc(d.phone)}</a>` : '—'}</dd></dl></section>
      ${upcoming.length ? `<section class="sec"><h2 class="section-label">Serving Next</h2><div class="list">${upcoming.map(i => `<div class="panel serving-next"><span><b>${esc(i.role)}</b><small>${esc(i.teamName)}</small></span><span>${esc(fmtShort(i.date))}</span></div>`).join('')}</div></section>` : ''}
      <section class="sec"><h2 class="section-label">Places I Serve</h2>${canEdit ? `<form id="leader-places-form" class="panel sec about-edit">${this.placesFields(this.placesDraft?.userId === p.userId ? this.placesDraft.places : d.places)}<p class="hint">Serving areas do not change app access.</p><button class="btn primary" ${this.saving ? 'disabled' : ''}>Save Places I Serve</button></form>` : d.places.length ? `<ul class="panel place-list">${d.places.map(x => `<li>${esc(x)}</li>`).join('')}</ul>` : '<div class="empty">No serving areas listed yet.</div>'}</section>${this.canManage() ? `<section class="panel sec about-edit"><h2 class="section-label">Manage Team Member</h2><p class="hint">Delete removes this person from RCI Leadership. Their Microsoft account, app permissions and ministry records stay the same.</p><button class="btn danger" data-act="leader-remove">Delete Leadership member</button></section>` : ''}${this.modal()}`;
  },
  async saveCard(p, changes) {
    if (!this.canEditAbout(p) || !this.data.leadership?.some(x => x.userId === p.userId)) throw new Error('Only this person or RCI Serve administrators can edit this profile.');
    const details = this.cleanDetails(changes), at = new Date().toISOString();
    const targetId = this.isSelf(p) && !this.canManage() ? S.me.id : p.userId;
    if (!DEMO) {
      const base = await Comm.list({...CHURCH_CAL,key:'serve'},'Team Board');
      await API.g(base,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fields:{Title:'Leadership contact info',ParentId:'hub-card:'+targetId,Body:JSON.stringify({userId:targetId,...details})}})});
    }
    this.cardDetailEvents.push({userId:targetId,...details,at,order:Date.now()});
    this.data.leadership = this.applyProfiles(this.data.leadership);
  },
  reset() { this.invalidate(); this.search = ""; this.open.clear(); this.data = {}; this.errors = {}; this.identities.clear(); this.photos.clear(); this.adding = false; this.draft = ''; this.draftName = ''; this.draftRole = ''; this.deleteKey = ''; this.demoLeadershipEvents = []; this.rolesLoaded = false; this.profiles = {}; this.leadershipSettings = {}; this.profileDetailEvents = []; this.cardDetailEvents = []; this.aboutId = ''; this.aboutEditing = false; this.accessStates = {}; this.editingProfile = false; this.profileDraft = null; if (this.baseHubAdmins) CHURCH_CAL.editors = [...this.baseHubAdmins]; }
};
document.addEventListener('submit', async e => {
  if (e.target.id !== 'leadership-form') return;
  e.preventDefault(); if (Rosters.saving || !Rosters.canManage()) return;
  const f = new FormData(e.target);
  Rosters.draft = String(f.get('email') || '').trim();
  Rosters.draftName = String(f.get('name') || '').trim();
  Rosters.draftRole = String(f.get('role') || '').trim().replace(/\s+/g,' ');
  Rosters.saving = true; render();
  try {
    if (!Rosters.draftName) throw new Error('Enter a full name.');
    const p = await Rosters.identity(Rosters.draft);
    await Rosters.save({ ...p, name: Rosters.draftName, role:Rosters.draftRole }, 'add');
    Rosters.adding = false; Rosters.draft = ''; Rosters.draftName = ''; Rosters.draftRole = ''; toast(Rosters.tagFor(p) ? 'Added to Leadership, Auxiliary Leaders, and Roles & Permissions.' : 'Added to Leadership and Roles & Permissions.');
  }
  catch (err) { toast(err.message || 'Unable to add this member.', true); }
  Rosters.saving = false; render();
});

document.addEventListener('submit', async e => {
  if (e.target.id !== 'roster-delete-form') return;
  e.preventDefault(); if (Rosters.saving || !Rosters.canManageTeam(Rosters.deleteKey)) return;
  const key = Rosters.deleteKey, id = String(new FormData(e.target).get('member') || '');
  const person = Rosters.data[key]?.find(p => (key === 'leadership' ? p.userId : p.rowId) === id);
  if (!person) return;
  Rosters.deleteSelection = id; Rosters.saving = true; render();
  try { await Rosters.deleteMember(key, person); Rosters.deleteKey = ''; if (S.view === 'leader-about' && key === 'leadership' && !Rosters.aboutPerson()){ S.view = 'teams'; try { sessionStorage.setItem('rci-serve:view',S.view); } catch (_) {} } toast('Member deleted from ' + (key === 'leadership' ? 'Leadership' : 'the team roster')); }
  catch (err) { toast(err.message || 'Unable to delete this member.', true); }
  Rosters.saving = false; render();
});

document.addEventListener('input', e => {
  if (e.target.closest('#leader-info-form') && Rosters.aboutDraft && ['first','birthday','phone'].includes(e.target.name)) Rosters.aboutDraft[e.target.name] = e.target.value;
  if (e.target.id === 'hub-profile-name' && Rosters.profileDraft) Rosters.profileDraft.name = e.target.value;
  if (e.target.closest('#hub-profile-form') && Rosters.profileDraft && ['first','birthday','phone'].includes(e.target.name)) Rosters.profileDraft[e.target.name] = e.target.value;
});
document.addEventListener('change', async e => {
  if (e.target.closest('#leader-places-form') && e.target.name === 'place') Rosters.placesDraft = {userId:Rosters.aboutId,places:[...e.target.closest('form').querySelectorAll('input[name=place]:checked')].map(x => x.value)};
  if (e.target.closest('#hub-profile-form') && e.target.name === 'place' && Rosters.profileDraft) Rosters.profileDraft.places = [...e.target.closest('form').querySelectorAll('input[name=place]:checked')].map(x => x.value);
  if (e.target.id !== 'hub-profile-photo') return;
  try { await Rosters.choosePhoto(e.target.files?.[0]); } catch(err) { toast(err.message,true); }
});
document.addEventListener('submit', async e => {
  if (e.target.id !== 'hub-profile-form') return;
  e.preventDefault(); if (Rosters.profileSaving || !Rosters.canEditProfile()) return;
  const f = new FormData(e.target), name = String(f.get('name') || '');
  Object.assign(Rosters.profileDraft,{first:String(f.get('first') || ''),birthday:String(f.get('birthday') || ''),phone:String(f.get('phone') || ''),places:f.getAll('place')});
  Rosters.profileSaving = true; render();
  try { await Rosters.saveProfile(name); toast('Profile updated'); } catch(err) { toast(err.message,true); }
  Rosters.profileSaving = false; render();
});

document.addEventListener('submit',async e => {
  if (!['leader-info-form','leader-places-form'].includes(e.target.id)) return;
  e.preventDefault(); const p = Rosters.aboutPerson(); if (!p || Rosters.saving || !Rosters.canEditAbout(p)) return;
  const f = new FormData(e.target), changes = e.target.id === 'leader-places-form' ? {places:f.getAll('place')} : {first:String(f.get('first') || ''),birthday:String(f.get('birthday') || ''),phone:String(f.get('phone') || '')};
  Rosters.saving = true; render();
  try { await Rosters.saveCard(p,changes); Rosters.aboutEditing = false; Rosters.placesDraft = null; toast('Profile updated'); } catch(err) { toast(err.message,true); }
  Rosters.saving = false; render();
});

// Search only the rosters already authorized for the current account.
document.addEventListener('input', e => {
  if (e.target.id === 'leader-abs-search'){ S.leaderAbsSearch = e.target.value; render(); return; }
  if (e.target.id !== 'roster-search') return;
  Rosters.search = e.target.value;
  render();
});

document.addEventListener('click', e => {
  const layoutBtn = e.target.closest('[data-act="teams-layout"]');
  if (layoutBtn) { Rosters.layout = layoutBtn.dataset.view; try { localStorage.setItem(Rosters.layoutKey(), Rosters.layout); } catch (_) {} render(); }
});

/* "RCI Serve Access Check Status" — a SharePoint list (same site as Church Calendar) tracking who's been
   invited to RCI Serve and who has actually signed in. Resolved by display name since no list ID was given. */
const ACCESS_LOG_LIST = "RCI Serve Access Check Status";
const AccessLog = {
  _meta: null, _metaTask: null, rows: null, loadTask: null, error: '', draft: { name: '', email: '' }, saving: false, open: new Set(['invited', 'active']),
  toggle(key) { this.open.has(key) ? this.open.delete(key) : this.open.add(key); render(); },
  async meta() {
    if (this._meta) return this._meta;
    if (this._metaTask) return this._metaTask;
    this._metaTask = (async () => {
      const siteId = API.sites.church?.siteId || (await API.g(`/sites/${CONFIG.siteHost}:${CHURCH_CAL.sitePath}?$select=id`)).id;
      const base = `/sites/${siteId}/lists`;
      const listId = (await API.g(`${base}/${encodeURIComponent(ACCESS_LOG_LIST)}?$select=id`)).id;
      let cols = [];
      try { cols = (await API.g(`${base}/${listId}/columns?$select=name,displayName`)).value || []; } catch (_) {}
      const col = label => cols.find(c => c.displayName === label)?.name || label.replace(/[^A-Za-z0-9]/g, '');
      return (this._meta = {
        base: `${base}/${listId}/items`,
        name: col('Name'), email: col('Email'), status: col('Access Status'),
        invited: col('Invitation Date'), first: col('First Successful Login'), last: col('Last Successful Login')
      });
    })().finally(() => { this._metaTask = null; });
    return this._metaTask;
  },
  async load(refresh) {
    if (DEMO) { this.rows = []; return; }
    if (this.loadTask && !refresh) return this.loadTask;
    this.loadTask = (async () => {
      try {
        const m = await this.meta();
        const sel = [m.name, m.email, m.status, m.invited, m.first, m.last].join(',');
        const raw = await API.all(`${m.base}?$expand=fields($select=${sel})&$top=2000`);
        this.rows = raw.map(r => ({
          id: String(r.id), name: r.fields[m.name] || '', email: lc(r.fields[m.email] || ''),
          status: r.fields[m.status] || '', invited: r.fields[m.invited] || '', first: r.fields[m.first] || '', last: r.fields[m.last] || ''
        })).sort((a, b) => a.name.localeCompare(b.name, 'en', { sensitivity: 'base' }));
        this.error = '';
      } catch (err) { this.error = err.message || 'Unable to load the access check list.'; }
    })().finally(() => { this.loadTask = null; render(); });
    return this.loadTask;
  },
  findByEmail(emails) {
    const mine = emails.map(lc);
    return this.rows?.find(r => mine.includes(r.email));
  },
  async invite(name, email) {
    if (!Rosters.canManage()) throw new Error('Only RCI Serve administrators can invite someone.');
    name = String(name || '').trim(); email = lc(String(email || '').trim());
    if (!name) throw new Error('Enter a name.');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Enter a valid email address.');
    if (!this.rows) await this.load();
    if (this.findByEmail([email])) throw new Error('This person is already on the list.');
    const m = await this.meta();
    await API.g(m.base, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ fields: { [m.name]: name, [m.email]: email, [m.status]: 'Invited', [m.invited]: new Date().toISOString() } }) });
    await this.load(true);
  },
  async recordLogin() {
    if (DEMO || !S.me) return;
    try {
      const m = await this.meta();
      if (!this.rows) await this.load();
      const now = new Date().toISOString();
      const existing = this.findByEmail(S.me.emails);
      if (existing) {
        const fields = { [m.status]: 'Successfully logged in', [m.last]: now };
        if (!existing.first) fields[m.first] = now;
        if (!existing.name && S.me.name) fields[m.name] = S.me.name;
        await API.g(`${m.base}/${existing.id}/fields`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(fields) });
      } else {
        await API.g(m.base, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ fields: { [m.name]: S.me.name || '', [m.email]: S.me.emails[0] || '', [m.status]: 'Successfully logged in', [m.first]: now, [m.last]: now } }) });
      }
      await this.load(true);
    } catch (err) { console.warn('Access check list: could not record sign-in.', err); }
  },
  accessRow(r, kind) {
    const fmt = d => d ? new Date(d).toLocaleString([], { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }) : '—';
    const detail = kind === 'active' ? `Last signed in ${fmt(r.last)}` : `Invited ${fmt(r.invited)}`;
    return `<li class="roster-row-item"><span class="roster-row"><span class="roster-avatar">${esc(initials(r.name || r.email))}</span><span class="rr-info"><span class="rr-name"><b>${esc(r.name || r.email)}</b></span><small class="muted">${esc(r.email)}</small><small class="muted">${esc(detail)}</small></span></span></li>`;
  },
  accessList(rows, kind, emptyText) {
    return rows.length ? `<ul class="roster-rows access-rows">${rows.map(r => this.accessRow(r, kind)).join('')}</ul>` : `<div class="empty" style="padding:14px">${esc(emptyText)}</div>`;
  },
  accessSection(key, label, rows, emptyText) {
    const opened = this.open.has(key);
    return `<section class="panel"><div class="team-title" style="padding:12px 14px 0"><h2 class="section-label" style="margin:0">${esc(label)}</h2><button class="roster-heading-toggle" data-act="access-toggle" data-k="${key}" aria-label="${esc(label)} list" aria-expanded="${opened}" aria-controls="access-${key}" style="flex:none"><span class="roster-count">${rows.length}</span><span class="roster-chevron" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><path d="m6 9 6 6 6-6"/></svg></span></button></div><div id="access-${key}" style="padding:0 14px 14px" ${opened ? '' : 'hidden'}>${opened ? this.accessList(rows, key, emptyText) : ''}</div></section>`;
  },
  // Which SharePoint-permission tier a signed-in person falls in, based on data the app already has:
  // RCI Serve administrators (CHURCH_CAL.editors, "RCI Serve Owners"-equivalent full control), RCI
  // Leadership members (granted Edit via the "RCI Serve Members" group), or everyone else who has
  // signed in (read-only / "RCI Serve Visitors").
  permLevels: {
    owner: { label: 'Admin — Full Control', color: 'var(--accent)' },
    member: { label: 'Leadership — Edit', color: 'var(--ok)' },
    visitor: { label: 'Signed in — Read', color: 'var(--muted)' }
  },
  permissionRows() {
    // Membership and sign-in history are separate: a new leader has a role before their first login.
    const logs=(this.rows || []).filter(r=>r.status==='Successfully logged in');
    const used=new Set(), rows=[];
    for(const person of (Rosters.data.leadership || [])) {
      const emails=new Set([person.email,...(person.emails || [])].filter(Boolean).map(lc));
      const history=logs.filter(r=>emails.has(lc(r.email)));
      history.forEach(r=>used.add(r));
      const newest=[...history].sort((a,b)=>String(b.last || '').localeCompare(String(a.last || '')))[0];
      rows.push({...newest,userId:person.userId,name:person.name,email:person.email || newest?.email || '',leadership:true,
        last:newest?.last || '',status:newest?.status || 'Not signed in'});
    }
    rows.push(...logs.filter(r=>!used.has(r)));
    return rows.sort((a,b)=>(a.name || a.email || '').localeCompare(b.name || b.email || '','en',{sensitivity:'base'}));
  },
  permLevel(r) {
    const email = lc(r.email);
    if (Rosters.hubAdmins().includes(email)) return 'owner';
    if (r.leadership || (Rosters.data.leadership || []).some(p => [p.email,...(p.emails || [])].filter(Boolean).map(lc).includes(email))) return 'member';
    return 'visitor';
  },
  loginBadge(r) {
    if (r?.status !== 'Successfully logged in') return '';
    return '<span class="access-login-badge" role="img" aria-label="Verified sign-in" title="Has signed in to RCI Serve"><svg viewBox="0 0 16 16" aria-hidden="true" focusable="false"><path d="m4 8 2.5 2.5L12 5"/></svg></span>';
  },
  permissionAvatar(r, perm, label) {
    return `<span class="access-avatar-wrap"><span class="roster-avatar access-ring-${perm}" title="${esc(label)}" aria-label="${esc(label)}">${esc(initials(r.name || r.email))}</span>${this.loginBadge(r)}</span>`;
  },
  // A key explaining what each ring color means, shown above the list.
  permLegend() {
    return `<div class="access-legend">${Object.entries(this.permLevels).map(([k, v]) =>
      `<span class="access-legend-item"><span class="access-legend-dot" style="background:${v.color}"></span>${esc(v.label)}</span>`).join('')}<span class="access-legend-item"><span class="access-login-key" aria-hidden="true">✓</span>Has signed in</span></div>`;
  },
  // A name-only row for the Teams page's "RCI Serve Access" section — no email, unlike accessRow above
  // (which still backs the unreachable-but-kept AccessLog.view()). List-view variant.
  teamsAccessRow(r) {
    const fmt = d => d ? new Date(d).toLocaleString([], { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }) : '—';
    const perm = this.permLevel(r), permLabel = this.permLevels[perm].label;
    return `<li class="roster-row-item"><span class="roster-row">${this.permissionAvatar(r,perm,permLabel)}<span class="rr-info"><span class="rr-name"><b>${esc(r.name || r.email)}</b></span><small class="muted">${r.last ? 'Last signed in '+esc(fmt(r.last)) : r.status === 'Successfully logged in' ? 'Has signed in' : 'Not signed in yet'}</small></span></span></li>`;
  },
  // Grid/"circles" variant of the row above, matching Rosters.person() styling.
  teamsAccessCard(r) {
    const perm = this.permLevel(r), permLabel = this.permLevels[perm].label;
    return `<li class="roster-person">${this.permissionAvatar(r,perm,permLabel)}<b>${esc(r.name || r.email)}</b></li>`;
  },
  // Only the signed-in RCI Serve administrator (canManage()) sees this — currently just Ashley, since
  // she's the only name in CHURCH_CAL.editors. Shown at the bottom of the Teams page, styled like the
  // "Your Ministries" heading, with the recheck action as an icon next to the header. Collapsible like a
  // team roster (chevron + count, backed by this.open) and follows the same grid/list view as the rest
  // of the Teams page (Rosters.getLayout()).
  teamsSection() {
    if (!Rosters.canManage()) return '';
    if (this.rows === null && !this.error) void this.load();
    const active = this.permissionRows();
    const key = 'teams', opened = this.open.has(key);
    const recheckBtn = `<button class="iconbtn sm${Rosters.recheckingAccess ? ' spin' : ''}" data-act="leadership-recheck-access" aria-label="Recheck Access" title="Recheck Access" ${Rosters.recheckingAccess ? 'disabled' : ''}>${ICON.refresh}</button>`;
    const toggleBtn = `<button class="roster-heading-toggle" data-act="access-toggle" data-k="${key}" aria-label="RCI Serve Access list" aria-expanded="${opened}" aria-controls="access-${key}"><span class="roster-count" aria-label="${active.length} people">${active.length}</span><span class="roster-chevron" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><path d="m6 9 6 6 6-6"/></svg></span></button>`;
    const body = this.error ? `<p class="hint" role="alert">${esc(this.error)}</p>`
      : !active.length ? '<p class="hint">No Leadership members or sign-ins to show yet.</p>'
      : this.permLegend() + (Rosters.getLayout() === 'list' ? `<ul class="roster-rows">${active.map(r => this.teamsAccessRow(r)).join('')}</ul>` : `<ul class="team-roster">${active.map(r => this.teamsAccessCard(r)).join('')}</ul>`);
    return `<h2 class="section-label" style="margin:18px 0 0">RCI Serve Access</h2><section class="panel"><div class="team-heading"><div class="team-title"><span class="t-ic leadership-icon">${Rosters.icons.access}</span><b>Roles &amp; Permissions</b>${toggleBtn}</div><div class="roster-actions">${recheckBtn}</div></div><div id="access-${key}" class="roster-section" ${opened ? '' : 'hidden'}>${opened ? `<div class="roster-content">${body}</div>` : ''}</div></section>`;
  },
  view() {
    if (!Rosters.canManage()) return '<h1 class="page">Access Check</h1><section class="panel pad"><p>Only RCI Serve administrators can view this.</p></section>';
    if (this.rows === null && !this.error) void this.load();
    const rows = this.rows || [];
    const invited = rows.filter(r => r.status !== 'Successfully logged in');
    const active = rows.filter(r => r.status === 'Successfully logged in');
    return `<h1 class="page">RCI Serve Access Check</h1>
      <section class="panel pad"><div class="sec"><h2 class="section-label">Invite Someone</h2></div><p class="hint">Adds them to the Access Check list as "Invited." It does not send an email or change app access.</p>
        <form id="access-invite-form" class="sec"><label for="access-invite-name">Name</label><input id="access-invite-name" name="name" maxlength="120" value="${esc(this.draft.name)}" required><label for="access-invite-email">Email</label><input id="access-invite-email" name="email" type="email" maxlength="200" value="${esc(this.draft.email)}" required><div class="acts2"><button class="btn primary" ${this.saving ? 'disabled' : ''}>${this.saving ? 'Adding…' : 'Add to list'}</button></div></form></section>
      ${this.error ? `<section class="panel pad"><div class="err">${esc(this.error)}</div><button class="btn" data-act="access-log-refresh">Try again</button></section>` : ''}
      ${this.accessSection('invited', 'Invited', invited, 'No one is waiting on an invite.')}
      ${this.accessSection('active', 'Has Access', active, 'No one has signed in yet.')}`;
  }
};
document.addEventListener('submit', async e => {
  if (e.target.id !== 'access-invite-form') return;
  e.preventDefault(); if (AccessLog.saving || !Rosters.canManage()) return;
  const f = new FormData(e.target);
  AccessLog.saving = true; render();
  try { await AccessLog.invite(String(f.get('name') || ''), String(f.get('email') || '')); AccessLog.draft = { name: '', email: '' }; toast('Added to the Access Check list.'); }
  catch (err) { toast(err.message || 'Unable to add this person.', true); }
  AccessLog.saving = false; render();
});
document.addEventListener('input', e => {
  if (e.target.id === 'access-invite-name') AccessLog.draft.name = e.target.value;
  if (e.target.id === 'access-invite-email') AccessLog.draft.email = e.target.value;
});
document.addEventListener('click', e => {
  if (e.target.closest('[data-act="access-log-refresh"]')) void AccessLog.load(true);
  const toggleBtn = e.target.closest('[data-act="access-toggle"]');
  if (toggleBtn) AccessLog.toggle(toggleBtn.dataset.k);
  if (e.target.closest('[data-act="leadership-recheck-access"]')) void Rosters.recheckAccess();
});
document.addEventListener('click', e => {
  if (!e.target.closest('[data-ministry-profile]')) return;
  try { sessionStorage.setItem('rci-serve:teams-return',JSON.stringify({id:S.me?.id,search:Rosters.search,open:[...Rosters.open]})); } catch (_) {}
});
