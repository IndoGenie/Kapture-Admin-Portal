import * as React from 'react';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf';
import pdfjsWorker from 'pdfjs-dist/legacy/build/pdf.worker.entry';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { IKaptureAdminProps, IKnowledgeFile } from './IKaptureAdminProps';
import styles from './KaptureAdmin.module.scss';

const DEPARTMENTS: string[] = ['HR', 'Finance', 'Marketing', 'Sales', 'Training and Development', 'IT', 'BES', 'AI', 'Technology', 'Operations'];
const OPERATIONS: string[] = ['Land Survey', 'Land Development', 'Structural', 'Visual Engineering', 'Mechanical', 'Building Services', 'Construction Engineering', 'Water and Drainage', 'Energy and Utilities', 'Heavy Civil and Infra'];
const CATEGORIES: string[] = ['SOP', 'Policy', 'Standards', 'Training Material', 'Video & Recorded Sessions', 'Work Instructions', 'Guidelines', 'Templates & Forms', 'Project Reference', 'Technical Documentation', 'Other'];
const TAG_OPTIONS: string[] = ['Process', 'Project', 'Client', 'Internal', 'Reference', 'Checklist', 'Guide', 'Template', 'CAD', 'BIM', 'Revit', 'AutoCAD', 'Structural', 'Mechanical', 'Quality', 'Delivery', 'Onboarding', 'Training', 'Best Practice', 'Lessons Learned', 'Troubleshooting', 'Safety', 'Compliance', 'Design', 'Engineering'];

interface IKaptureCollection { id: string; title: string; description?: string; paths?: string[]; department?: string; category?: string; mustRead?: boolean; }
interface IKaptureConfig { primaryColor: string; accentColor: string; heroTitle: string; heroSubtitle: string; logoUrl: string; showTopics: boolean; showLatest: boolean; showVideos: boolean; fontFamily: string; heroAlignment: string; heroEyebrow?: string; heroHighlight?: string; searchPlaceholder?: string; collectionHeading?: string; latestHeading?: string; latestDescription?: string; learningHeading?: string; learningDescription?: string; showRecommendations?: boolean; recommendationHeading?: string; recommendationDescription?: string; latestLimit?: number; videoLimit?: number; synonyms?: { [term: string]: string[] }; collections?: IKaptureCollection[]; }
const DEFAULT_CONFIG: IKaptureConfig = { primaryColor: '#e33237', accentColor: '#f6d75b', heroTitle: 'Indovance Knowledge Hub', heroSubtitle: 'One place to capture, organise and share the knowledge that powers Indovance.', logoUrl: '', showTopics: true, showLatest: true, showVideos: true, fontFamily: 'Segoe UI', heroAlignment: 'left', heroEyebrow: 'INDOVANCE KNOWLEDGE HUB', heroHighlight: 'Find what moves you forward.', searchPlaceholder: 'What would you like to learn today?', collectionHeading: 'Explore collections', latestHeading: 'Recently added', latestDescription: 'The latest resources from across Indovance.', learningHeading: 'Learning on demand', learningDescription: 'Training videos and knowledge sessions from your colleagues.', showRecommendations: true, recommendationHeading: 'Recommended for your work', recommendationDescription: 'Knowledge selected to help you in your role.', latestLimit: 6, videoLimit: 4, synonyms: { leave: ['time off', 'absence', 'holiday'], 'work from home': ['wfh', 'remote work'] }, collections: [] };
interface IState {
  activeView: 'workspace' | 'settings' | 'insights'; isSuperAdmin: boolean; allowedDepartments: string[]; canUpload: boolean; configLoading: boolean; configSaving: boolean; config: IKaptureConfig; configMessage: string; feedbackLoading: boolean; feedbackError: string; feedbackItems: any[]; feedbackSearch: string; feedbackDepartment: string; feedbackVote: string; articlePage: number; recentPage: number; customTagInput: string; customTagOptions: string[]; synonymsText: string;
  files: IKnowledgeFile[]; loading: boolean; uploading: boolean; editingFile?: IKnowledgeFile; editTitle: string; editDepartment: string; editSubDepartment: string; editCategory: string; editDescription: string; editTags: string; editMustRead: boolean; metadataSaving: boolean; message: string; error: string;
  selectedFile?: File; selectedFiles: File[]; failedFiles: File[]; uploadProgress: string; page: number; pageSize: number; previewFile?: IKnowledgeFile; previewUrl: string; previewLoading: boolean; previewError: string; readerPages: string[]; readerHtml: string; department: string; subDepartment: string; category: string; description: string; tags: string[]; search: string; filterDepartment: string; filterCategory: string; manifest: { [name: string]: { department: string; subDepartment: string; category: string; description: string; tags: string } };
}

export default class KaptureAdmin extends React.Component<IKaptureAdminProps, IState> {
  constructor(props: IKaptureAdminProps) {
    super(props);
    this.state = { activeView: 'workspace', isSuperAdmin: false, allowedDepartments: [], canUpload: false, configLoading: true, configSaving: false, config: { ...DEFAULT_CONFIG }, configMessage: '', feedbackLoading: false, feedbackError: '', feedbackItems: [], feedbackSearch: '', feedbackDepartment: '', feedbackVote: '', articlePage: 1, recentPage: 1, customTagInput: '', customTagOptions: [], synonymsText: Object.keys(DEFAULT_CONFIG.synonyms || {}).map(k => `${k} = ${(DEFAULT_CONFIG.synonyms || {})[k].join(', ')}`).join('\n'), files: [], loading: true, uploading: false, editingFile: undefined, editTitle: '', editDepartment: '', editSubDepartment: '', editCategory: '', editDescription: '', editTags: '', editMustRead: false, metadataSaving: false, message: '', error: '', selectedFiles: [], failedFiles: [], uploadProgress: '', page: 1, pageSize: 8, previewUrl: '', previewLoading: false, previewError: '', readerPages: [], readerHtml: '', department: '', subDepartment: '', category: '', description: '', tags: [], search: '', filterDepartment: '', filterCategory: '', manifest: {} };
  }
  public componentDidMount(): void { this.initialize(); }
  private async initialize(): Promise<void> { await this.loadAdminSettings(); await this.loadFiles(); }
  private api = (path: string): string => `${this.props.siteUrl}/_api${path}`;
  private async loadAdminSettings(): Promise<void> {
    try {
      const userResponse = await this.request(this.api('/web/currentuser?$select=Id,IsSiteAdmin'), 'GET');
      const user = userResponse.ok ? await userResponse.json() : {};
      let allowed = !!user.IsSiteAdmin;
      const groupsResponse = await this.request(this.api('/web/currentuser/groups?$select=Title'), 'GET');
      let departments: string[] = [];
      if (groupsResponse.ok) {
        const groups = await groupsResponse.json();
        const titles: string[] = (groups.value || []).map((g: any) => String(g.Title || '').trim());
        const normalisedTitles = titles.map((title: string) => title.toLocaleLowerCase());
        allowed = allowed || normalisedTitles.indexOf('kapture super admins') >= 0;
        departments = titles.filter((title: string) => title.toLocaleLowerCase().indexOf('kapture admins - ') === 0).map((title: string) => title.substring('Kapture Admins - '.length).trim()).filter((department: string) => DEPARTMENTS.some(d => d.toLocaleLowerCase() === department.toLocaleLowerCase())).map((department: string) => DEPARTMENTS.filter(d => d.toLocaleLowerCase() === department.toLocaleLowerCase())[0]);
      }
      this.setState({ isSuperAdmin: allowed, allowedDepartments: departments, canUpload: allowed || departments.length > 0, department: departments.length === 1 && !allowed ? departments[0] : '' });
      const root = this.props.repositoryFolder.replace(/\/$/, '');
      const cfgResponse = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(root + '/_KaptureConfig.json')}')/$value`), 'GET');
      if (cfgResponse.ok) { const saved = JSON.parse(await cfgResponse.text()); const merged = { ...DEFAULT_CONFIG, ...saved }; this.setState({ config: merged, synonymsText: Object.keys(merged.synonyms || {}).map(k => `${k} = ${merged.synonyms[k].join(', ')}`).join('\n') }); }
    } catch (_) { /* Settings remain at the Indovance defaults until the config file is available. */ }
    this.setState({ configLoading: false });
  }
  private saveAdminSettings = async (): Promise<void> => {
    if (!this.state.isSuperAdmin) { this.setState({ configMessage: 'Only Kapture Super Admins can publish platform settings.' }); return; }
    this.setState({ configSaving: true, configMessage: '' });
    try {
      const root = this.props.repositoryFolder.replace(/\/$/, '');
      const filePath = `${root}/_KaptureConfig.json`;
      const exists = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(filePath)}')?$select=Name`), 'GET');
      const configToSave = { ...this.state.config, synonyms: this.state.synonymsText.split(/\r?\n/).reduce((map: { [key: string]: string[] }, line: string) => { const parts = line.split('='); const term = (parts.shift() || '').trim(); const values = parts.join('=').split(',').map(v => v.trim()).filter(Boolean); if (term && values.length) map[term] = values; return map; }, {}) };
      const blob = new Blob([JSON.stringify(configToSave, null, 2)], { type: 'application/json' });
      if (exists.ok) {
        const update = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(filePath)}')/$value`), 'POST', blob, { 'X-HTTP-Method': 'PUT', 'IF-MATCH': '*' });
        if (!update.ok) throw new Error(`SharePoint could not update Kapture configuration (${update.status}).`);
      } else if (exists.status === 404) {
        const create = await this.request(this.api(`/web/GetFolderByServerRelativeUrl('${this.escapeOData(root)}')/Files/add(url='_KaptureConfig.json',overwrite=false)`), 'POST', blob);
        if (!create.ok) throw new Error(`SharePoint could not create Kapture configuration (${create.status}).`);
      } else throw new Error(`Could not check Kapture configuration (${exists.status}).`);
      this.setState({ configMessage: 'Settings published. Refresh the Employee Wiki to load the new configuration.', configSaving: false });
    } catch (e) { this.setState({ configMessage: e instanceof Error ? e.message : 'Unable to save settings.', configSaving: false }); }
  };

  private loadFeedbackInsights = async (): Promise<void> => {
    if (!this.state.isSuperAdmin) return;
    this.setState({ feedbackLoading: true, feedbackError: '' });
    try {
      const firstUrl = this.api("/web/lists/GetByTitle('KaptureWikiFeedback')/items?$select=Id,Title,ArticlePath,ArticleTitle,Vote,Comments,UserEmail,Department,Category,Created&$orderby=Created desc&$top=500");
      const allItems: any[] = []; let nextUrl: string | undefined = firstUrl; let firstPage = true;
      while (nextUrl) {
        const response: SPHttpClientResponse = await this.request(nextUrl, 'GET');
        if (firstPage && response.status === 404) throw new Error("The KaptureWikiFeedback list has not been created yet.");
        if (!response.ok) throw new Error(`Unable to read KaptureWikiFeedback (${response.status}). Check that this account has permission to view all feedback items.`);
        const payload: { value?: any[]; '@odata.nextLink'?: string; 'odata.nextLink'?: string } = await response.json();
        allItems.push(...(payload.value || []));
        nextUrl = payload['@odata.nextLink'] || payload['odata.nextLink'] || undefined; firstPage = false;
      }
      this.setState({ feedbackItems: allItems, feedbackLoading: false, articlePage: 1, recentPage: 1 });
    } catch (e) { this.setState({ feedbackLoading: false, feedbackError: e instanceof Error ? e.message : 'Unable to load feedback.' }); }
  };
  private renderInsights(): React.ReactElement<any> {
    const items = this.state.feedbackItems || [];
    const yes = items.filter(x => String(x.Vote || '').toLowerCase() === 'yes').length;
    const no = items.filter(x => String(x.Vote || '').toLowerCase() === 'no').length;
    const rated = yes + no; const positive = rated ? Math.round(yes / rated * 100) : 0;
    const byArticle: { [key: string]: any } = {};
    items.forEach(x => { const key = String(x.ArticlePath || x.Title || x.ArticleTitle || 'Unknown article'); if (!byArticle[key]) byArticle[key] = { key, title: x.ArticleTitle || x.Title || 'Untitled article', yes: 0, no: 0, comments: 0 }; if (String(x.Vote || '').toLowerCase() === 'yes') byArticle[key].yes++; if (String(x.Vote || '').toLowerCase() === 'no') byArticle[key].no++; if (String(x.Comments || '').trim()) byArticle[key].comments++; });
    const articles = Object.keys(byArticle).map(k => byArticle[k]).sort((a,b) => (b.yes+b.no)-(a.yes+a.no));
    const recent = items.filter(x => (!this.state.feedbackDepartment || x.Department === this.state.feedbackDepartment) && (!this.state.feedbackVote || String(x.Vote || '').toLowerCase() === this.state.feedbackVote) && (!this.state.feedbackSearch || [x.ArticleTitle,x.Title,x.Comments,x.UserEmail].join(' ').toLowerCase().indexOf(this.state.feedbackSearch.toLowerCase()) >= 0));
    const articlePageSize = 10, recentPageSize = 10;
    const articlePages = Math.max(1, Math.ceil(articles.length / articlePageSize)); const recentPages = Math.max(1, Math.ceil(recent.length / recentPageSize));
    const visibleArticles = articles.slice((this.state.articlePage-1)*articlePageSize, this.state.articlePage*articlePageSize);
    const visibleRecent = recent.slice((this.state.recentPage-1)*recentPageSize, this.state.recentPage*recentPageSize);
    const departments = items.map(x => String(x.Department || '').trim()).filter((d, i, all) => !!d && all.indexOf(d) === i).sort();
    const buckets: { [key: string]: number } = {};
    items.forEach(x => { const d = new Date(x.Created); if (!isNaN(d.getTime())) { const k = `${d.getFullYear()}-${('0' + (d.getMonth()+1)).slice(-2)}`; buckets[k] = (buckets[k] || 0) + 1; } });
    const months = Object.keys(buckets).sort().slice(-6); const maxMonth = Math.max(1, ...months.map(m => buckets[m]));
    const card: React.CSSProperties = { background:'#fff', border:'1px solid #e2e8f0', borderRadius:14, padding:18, boxShadow:'0 8px 24px rgba(15,23,42,.04)' };
    const metric: React.CSSProperties = { fontSize:30, fontWeight:750, color:'#1e293b', lineHeight:1.15, marginTop:8 };
    const pager = (page: number, pages: number, setPage: (next: number) => void, total: number): React.ReactElement<any> => <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,marginTop:12,fontSize:12,color:'#64748b'}}><span>Page {page} of {pages} · {total} records</span><div style={{display:'flex',gap:7}}><button className={styles.refresh} disabled={page<=1} onClick={()=>setPage(page-1)}>Previous</button><button className={styles.refresh} disabled={page>=pages} onClick={()=>setPage(page+1)}>Next</button></div></div>;
    return <section style={{display:'grid',gap:18}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:12,flexWrap:'wrap'}}><div><span className={styles.kicker}>EMPLOYEE EXPERIENCE</span><h2 style={{margin:'5px 0'}}>Feedback & content insights</h2><p style={{margin:0,color:'#64748b'}}>Article usefulness signals submitted by employees. Restricted to authorised Super Admins.</p></div><div style={{display:'flex',gap:8}}><button className={styles.refresh} onClick={()=>this.setState({activeView:'workspace'})}>← Back to workspace</button><button className={styles.refresh} onClick={this.loadFeedbackInsights} disabled={this.state.feedbackLoading}>{this.state.feedbackLoading ? 'Refreshing…' : '↻ Refresh insights'}</button></div></div>
      {this.state.feedbackError && <div className={styles.error}>{this.state.feedbackError}</div>}
      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(165px,1fr))',gap:12}}>{[{label:'Total responses',value:rated,sub:'All loaded submissions'},{label:'Positive responses',value:yes,sub:'Found this useful'},{label:'Needs improvement',value:no,sub:'Not yet useful'},{label:'Positive rating',value:`${positive}%`,sub:'Of submitted ratings'},{label:'Articles rated',value:articles.length,sub:'Distinct article paths'}].map(m=><div style={card} key={m.label}><small style={{color:'#64748b'}}>{m.label}</small><div style={metric}>{m.value}</div><small style={{color:'#94a3b8'}}>{m.sub}</small></div>)}</div>
      <div style={{display:'grid',gridTemplateColumns:'minmax(0,1.5fr) minmax(260px,1fr)',gap:14}}>
        <div style={card}><h3 style={{marginTop:0}}>Article-level feedback</h3><p style={{color:'#64748b',fontSize:12}}>Ranked by employee response count.</p>{articles.length ? <><div style={{overflowX:'auto'}}><table style={{width:'100%',borderCollapse:'collapse',fontSize:13}}><thead><tr style={{textAlign:'left',color:'#64748b',borderBottom:'1px solid #e2e8f0'}}><th style={{padding:'10px 6px'}}>Article</th><th>Yes</th><th>Not yet</th><th>Positive</th><th>Comments</th></tr></thead><tbody>{visibleArticles.map(a=><tr key={a.key} style={{borderBottom:'1px solid #f1f5f9'}}><td style={{padding:'11px 6px',fontWeight:650,minWidth:180}}>{a.title}</td><td>{a.yes}</td><td>{a.no}</td><td>{a.yes+a.no ? `${Math.round(a.yes/(a.yes+a.no)*100)}%` : '—'}</td><td>{a.comments}</td></tr>)}</tbody></table></div>{pager(this.state.articlePage,articlePages,(page)=>this.setState({articlePage:page}),articles.length)}</> : <p style={{color:'#94a3b8'}}>No article feedback has been submitted yet.</p>}</div>
        <div style={card}><h3 style={{marginTop:0}}>Response trend</h3><p style={{color:'#64748b',fontSize:12}}>Feedback submissions by month.</p>{months.length ? months.map(m=><div key={m} style={{margin:'14px 0'}}><div style={{display:'flex',justifyContent:'space-between',fontSize:12,marginBottom:5}}><span>{m}</span><b>{buckets[m]}</b></div><div style={{height:9,background:'#f1f5f9',borderRadius:20,overflow:'hidden'}}><div style={{height:'100%',width:`${buckets[m]/maxMonth*100}%`,background:'#e33237',borderRadius:20}} /></div></div>) : <p style={{color:'#94a3b8'}}>Trend data will appear after feedback is submitted.</p>}</div>
      </div>
      <div style={card}><div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,flexWrap:'wrap'}}><div><h3 style={{marginTop:0,marginBottom:4}}>Recent employee feedback</h3><p style={{fontSize:12,color:'#64748b',margin:0}}>Search and filter submissions. Ten records are shown per page.</p></div><div style={{display:'flex',gap:8,flexWrap:'wrap'}}><input aria-label="Search feedback" value={this.state.feedbackSearch} onChange={e=>this.setState({feedbackSearch:e.target.value,recentPage:1})} placeholder="Search article, comment or email…" style={{minWidth:220,padding:'9px 10px',border:'1px solid #dbe1e8',borderRadius:8}}/><select aria-label="Filter department" value={this.state.feedbackDepartment} onChange={e=>this.setState({feedbackDepartment:e.target.value,recentPage:1})} style={{padding:'9px',border:'1px solid #dbe1e8',borderRadius:8}}><option value="">All departments</option>{departments.map(d=><option key={d} value={d}>{d}</option>)}</select><select aria-label="Filter vote" value={this.state.feedbackVote} onChange={e=>this.setState({feedbackVote:e.target.value,recentPage:1})} style={{padding:'9px',border:'1px solid #dbe1e8',borderRadius:8}}><option value="">All responses</option><option value="yes">Positive</option><option value="no">Needs improvement</option></select></div></div>
      {visibleRecent.length ? visibleRecent.map((x,i)=><div key={x.Id || i} style={{padding:'12px 0',borderTop:'1px solid #f1f5f9',display:'grid',gridTemplateColumns:'minmax(160px,1.3fr) minmax(120px,1fr) auto',gap:12,alignItems:'start'}}><div><b>{x.ArticleTitle || x.Title || 'Untitled article'}</b><small style={{display:'block',color:'#94a3b8',marginTop:4}}>{x.Department || 'Department not specified'} · {x.Category || 'Category not specified'}</small></div><div style={{fontSize:13,color:'#475569'}}>{x.Comments || 'No comment provided'}</div><div style={{fontSize:12,fontWeight:700,color:String(x.Vote).toLowerCase()==='yes'?'#16845b':'#b45309'}}>{String(x.Vote).toLowerCase()==='yes'?'👍 Yes':'👎 Not yet'}<small style={{display:'block',fontWeight:400,color:'#94a3b8',marginTop:4}}>{x.Created ? new Date(x.Created).toLocaleDateString() : ''}</small></div></div>) : <p style={{color:'#94a3b8'}}>No feedback records match these filters.</p>}
      {recent.length>0 && pager(this.state.recentPage,recentPages,(page)=>this.setState({recentPage:page}),recent.length)}</div>
      <p style={{fontSize:11,color:'#94a3b8',margin:0}}>This dashboard reports submitted feedback only. Page views, unique visitors, searches and reading completion are not yet instrumented.</p>
    </section>;
  }
  private escapeOData = (value: string): string => value.replace(/'/g, "''");
  private async request(url: string, method: string, body?: string | Blob, extraHeaders?: { [key: string]: string }): Promise<SPHttpClientResponse> {
    const headers: { [key: string]: string } = { Accept: 'application/json;odata=nometadata' };
    if (method !== 'GET') headers['Content-Type'] = body instanceof Blob ? 'application/octet-stream' : 'application/json;odata=nometadata';
    if (extraHeaders) Object.keys(extraHeaders).forEach(key => { headers[key] = extraHeaders[key]; });
    return this.props.spHttpClient.fetch(url, SPHttpClient.configurations.v1, { method, headers, body: body as any });
  }
  private async ensureFolder(path: string): Promise<void> {
    const check = await this.request(this.api(`/web/GetFolderByServerRelativeUrl('${this.escapeOData(path)}')`), 'GET');
    if (check.ok) return;
    const add = await this.request(this.api(`/web/folders/add('${this.escapeOData(path)}')`), 'POST', JSON.stringify({}));
    if (!add.ok) throw new Error(`Could not create repository folder '${path}'. Check SharePoint permissions. (${add.status})`);
  }
  private async ensureDestination(): Promise<string> {
    const root = this.props.repositoryFolder.replace(/\/$/, '');
    await this.ensureFolder(root);
    let destination = root;
    if (this.state.department === 'Operations') {
      destination += '/Operations'; await this.ensureFolder(destination);
      destination += `/${this.state.subDepartment}`; await this.ensureFolder(destination);
    } else {
      destination += `/${this.state.department}`; await this.ensureFolder(destination);
    }
    destination += `/${this.state.category}`; await this.ensureFolder(destination);
    return destination;
  }
  private async readIndex(): Promise<{ [key: string]: any }> {
    const root = this.props.repositoryFolder.replace(/\/$/, '');
    const url = this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(root + '/_KaptureIndex.json')}')/$value`);
    const response = await this.request(url, 'GET');
    if (response.status === 404) return {};
    if (!response.ok) throw new Error(`Could not read _KaptureIndex.json (${response.status}).`);
    try { return JSON.parse(await response.text()); } catch (_) { throw new Error('The existing _KaptureIndex.json is not valid JSON; it was not overwritten.'); }
  }
  private async writeIndex(index: { [key: string]: any }): Promise<void> {
    const root = this.props.repositoryFolder.replace(/\/$/, '');
    const filePath = `${root}/_KaptureIndex.json`;
    const fileUrl = this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(filePath)}')/$value`);
    const content = JSON.stringify(index);
    // Update the existing JSON file in place. SharePoint's file-content endpoint
    // requires POST + X-HTTP-Method: PUT and an IF-MATCH header.
    const exists = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(filePath)}')?$select=Name`), 'GET');
    if (exists.ok) {
      const update = await this.request(fileUrl, 'POST', new Blob([content], { type: 'application/json' }), { 'X-HTTP-Method': 'PUT', 'IF-MATCH': '*' });
      if (!update.ok) throw new Error(`SharePoint could not update _KaptureIndex.json (${update.status}).`);
      return;
    }
    if (exists.status !== 404) throw new Error(`Could not check _KaptureIndex.json (${exists.status}).`);
    // First-time creation through the folder Files API.
    const createUrl = this.api(`/web/GetFolderByServerRelativeUrl('${this.escapeOData(root)}')/Files/add(url='_KaptureIndex.json',overwrite=true)`);
    const create = await this.request(createUrl, 'POST', new Blob([content], { type: 'application/json' }));
    if (!create.ok) throw new Error(`SharePoint could not create _KaptureIndex.json (${create.status}).`);
  }
  private async readPagedCollection(url: string): Promise<any[]> {
    const results: any[] = [];
    let nextUrl: string | undefined = url;
    while (nextUrl) {
      const response = await this.request(nextUrl, 'GET');
      if (!response.ok) throw new Error(`SharePoint returned ${response.status} while reading a repository folder. Confirm you have at least read access to the Kapture Knowledge Repository.`);
      const data: any = await response.json();
      results.push(...(data.value || []));
      nextUrl = data['@odata.nextLink'] || data['odata.nextLink'] || undefined;
    }
    return results;
  }
  private async collectFolderFiles(folderPath: string, output: any[]): Promise<void> {
    const escaped = this.escapeOData(folderPath);
    const base = `/web/GetFolderByServerRelativeUrl('${escaped}')`;
    const files = await this.readPagedCollection(this.api(`${base}/Files?$select=Name,ServerRelativeUrl,Length,TimeLastModified`));
    files.forEach((file: any) => { if (file.Name !== '_KaptureIndex.json') output.push(file); });
    const folders = await this.readPagedCollection(this.api(`${base}/Folders?$select=Name,ServerRelativeUrl`));
    for (const folder of folders) {
      if (!folder.Name || folder.Name === 'Forms' || !folder.ServerRelativeUrl) continue;
      // Repository discovery is intentionally independent of upload-role membership.
      // SharePoint folder permissions determine which files the signed-in user can read.
      // Department role checks remain enforced by the upload form and uploadBatch().
      await this.collectFolderFiles(folder.ServerRelativeUrl, output);
    }
  }
  private async loadFiles(): Promise<void> {
    this.setState({ loading: true, error: '' });
    try {
      const root = this.props.repositoryFolder.replace(/\/$/, '');
      const escapedRoot = this.escapeOData(root);
      const folderCheck = await this.request(this.api(`/web/GetFolderByServerRelativeUrl('${escapedRoot}')?$select=ServerRelativeUrl,Name`), 'GET');
      if (!folderCheck.ok) throw new Error(`The repository folder was not found at '${root}' (${folderCheck.status}). Confirm it exists inside the Documents library and that you can open it.`);
      // Enumerate the repository through the folder REST API. The previous
      // list-items query used startswith(FileDirRef, ...) and caused HTTP 400
      // in this tenant. Folder enumeration avoids that unsupported filter.
      const allItems: any[] = [];
      await this.collectFolderFiles(root, allItems);
      const index = await this.readIndex();
      const prefix = `${root}/`;
      const files: IKnowledgeFile[] = allItems.filter((item: any) => item.ServerRelativeUrl && item.ServerRelativeUrl.indexOf(prefix) === 0).map((item: any) => {
        const parent = String(item.ServerRelativeUrl).substring(0, String(item.ServerRelativeUrl).lastIndexOf('/'));
        const relative = parent.substring(prefix.length).split('/').filter(Boolean);
        const department = relative[0] || '';
        const subDepartment = department === 'Operations' ? (relative[1] || '') : '';
        const category = department === 'Operations' ? (relative[2] || '') : (relative[1] || '');
        const extra = index[item.ServerRelativeUrl] || {};
        return { Name: item.Name, ServerRelativeUrl: item.ServerRelativeUrl, Length: String(item.Length || 0), TimeLastModified: item.TimeLastModified || '', Department: extra.department || department, SubDepartment: extra.subDepartment || subDepartment, Category: extra.category || category, Tags: Array.isArray(extra.tags) ? extra.tags.join('; ') : (extra.tags || ''), Description: extra.description || '', DisplayTitle: extra.displayTitle || '', MustRead: !!extra.mustRead } as IKnowledgeFile;
      }).filter((f: IKnowledgeFile) => DEPARTMENTS.indexOf(f.Department || '') >= 0);
      const discoveredTags: string[] = []; Object.keys(index).forEach(path => { const raw = index[path] && index[path].tags; (Array.isArray(raw) ? raw : String(raw || '').split(';')).forEach((value: string) => { const tag = String(value || '').trim(); if (tag && TAG_OPTIONS.indexOf(tag) < 0 && discoveredTags.indexOf(tag) < 0) discoveredTags.push(tag); }); });
      this.setState({ files, customTagOptions: discoveredTags, loading: false });
    } catch (e) { this.setState({ loading: false, error: e instanceof Error ? e.message : 'Unable to load repository documents.' }); }
  }
  private beginEditMetadata = (file: IKnowledgeFile): void => {
    if (!this.state.isSuperAdmin && (!file.Department || this.state.allowedDepartments.indexOf(file.Department) < 0)) { this.setState({ error: 'You do not have permission to edit metadata for this department.' }); return; }
    this.setState({ editingFile: file, editTitle: file.DisplayTitle || file.Name, editDepartment: file.Department || '', editSubDepartment: file.SubDepartment || '', editCategory: file.Category || '', editDescription: file.Description || '', editTags: file.Tags || '', editMustRead: !!file.MustRead, error: '', message: '' });
  };
  private saveMetadata = async (): Promise<void> => {
    const file = this.state.editingFile; if (!file) return;
    const department = this.state.editDepartment; const category = this.state.editCategory;
    if (!department || !category || (!this.state.isSuperAdmin && this.state.allowedDepartments.indexOf(department) < 0) || (department === 'Operations' && !this.state.editSubDepartment)) { this.setState({ error: 'Select a permitted department, category and Operations sub-department where applicable.' }); return; }
    this.setState({ metadataSaving: true, error: '', message: '' });
    try {
      const index = await this.readIndex(); const old = index[file.ServerRelativeUrl] || {};
      index[file.ServerRelativeUrl] = { ...old, displayTitle: this.state.editTitle.trim() || file.Name, department, subDepartment: department === 'Operations' ? this.state.editSubDepartment : '', category, description: this.state.editDescription.trim(), tags: this.state.editTags.split(/[;,]/).map(t => t.trim()).filter(Boolean), mustRead: this.state.editMustRead, updated: new Date().toISOString(), updatedBy: this.props.displayName || 'Kapture Admin' };
      await this.writeIndex(index);
      const updated = { ...file, Department: department, SubDepartment: department === 'Operations' ? this.state.editSubDepartment : '', Category: category, Description: this.state.editDescription.trim(), Tags: this.state.editTags.split(/[;,]/).map(t=>t.trim()).filter(Boolean).join('; '), DisplayTitle: this.state.editTitle.trim() || file.Name, MustRead: this.state.editMustRead };
      this.setState(state => ({ files: state.files.map(f => f.ServerRelativeUrl === file.ServerRelativeUrl ? updated : f), editingFile: undefined, metadataSaving: false, message: `Metadata updated for ${file.Name}. The SharePoint document itself was not changed.` }));
    } catch (e) { this.setState({ metadataSaving: false, error: e instanceof Error ? e.message : 'Unable to update document metadata.' }); }
  };
  private reindexMissingMetadata = async (): Promise<void> => {
    if (!this.state.isSuperAdmin) return;
    this.setState({ metadataSaving: true, error: '', message: '' });
    try {
      const index = await this.readIndex(); let added = 0;
      this.state.files.forEach(file => { if (!index[file.ServerRelativeUrl]) { index[file.ServerRelativeUrl] = { department: file.Department || '', subDepartment: file.SubDepartment || '', category: file.Category || '', description: '', tags: [], updated: new Date().toISOString(), reindexed: true }; added++; } });
      if (added) await this.writeIndex(index);
      this.setState({ metadataSaving: false, message: added ? `Re-indexed ${added} existing document(s). No files were moved, uploaded or modified.` : 'All repository documents already have index entries.' });
    } catch (e) { this.setState({ metadataSaving: false, error: e instanceof Error ? e.message : 'Unable to re-index repository documents.' }); }
  };
  private onFileChange = (event: React.ChangeEvent<HTMLInputElement>): void => { const files = event.target.files ? Array.prototype.slice.call(event.target.files) as File[] : []; this.setState({ selectedFiles: files, selectedFile: files[0], failedFiles: [], message: '', error: '' }); };
  private parseCsv(text: string): string[][] {
    const rows: string[][] = []; let row: string[] = []; let cell = ''; let quoted = false;
    for (let i = 0; i < text.length; i++) { const ch = text[i]; if (ch === '"' && quoted && text[i + 1] === '"') { cell += '"'; i++; } else if (ch === '"') quoted = !quoted; else if (ch === ',' && !quoted) { row.push(cell); cell = ''; } else if ((ch === '\n' || ch === '\r') && !quoted) { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cell); if (row.some(v => v.trim())) rows.push(row); row = []; cell = ''; } else cell += ch; }
    row.push(cell); if (row.some(v => v.trim())) rows.push(row); return rows;
  }
  private onManifestChange = async (event: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const file = event.target.files && event.target.files[0]; if (!file) return;
    try { const rows = this.parseCsv(await file.text()); if (rows.length < 2) throw new Error('The manifest has no document rows.'); const headers = rows[0].map(h => h.trim().toLowerCase()); const col = (name: string) => headers.indexOf(name.toLowerCase());
      if (col('filename') < 0 || col('department') < 0 || col('category') < 0) throw new Error('Manifest must include FileName, Department and Category columns.');
      const manifest: any = {}; rows.slice(1).forEach(r => { const name = (r[col('filename')] || '').trim(); if (name) manifest[name] = { department: (r[col('department')] || '').trim(), subDepartment: col('subdepartment') >= 0 ? (r[col('subdepartment')] || '').trim() : '', category: (r[col('category')] || '').trim(), description: col('description') >= 0 ? (r[col('description')] || '').trim() : '', tags: col('tags') >= 0 ? (r[col('tags')] || '').trim() : '' }; });
      this.setState({ manifest, message: `Loaded metadata for ${Object.keys(manifest).length} files from the manifest.`, error: '' });
    } catch (e) { this.setState({ error: e instanceof Error ? e.message : 'Could not read manifest.' }); }
    event.target.value = '';
  };
  private downloadManifestTemplate = (): void => {
    const csv = 'FileName,Department,SubDepartment,Category,Description,Tags\r\n"Example-SOP.pdf",Mechanical,,SOP,"Purpose and scope","Process; Quality"\r\n"Example-Training.pdf",Operations,"Building Services","Training Material","Training reference","Training; Reference"';
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' }); const url = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = url; a.download = 'Kapture-Bulk-Upload-Manifest.csv'; a.click(); URL.revokeObjectURL(url);
  };
  private async uploadBatch(): Promise<void> {
    const files = this.state.failedFiles.length ? this.state.failedFiles : this.state.selectedFiles;
    if (!files.length) { this.setState({ error: 'Choose one or more files before uploading.' }); return; }
    if (!this.state.canUpload) { this.setState({ error: 'Your account is not assigned as a Kapture Super Admin or Department Admin.' }); return; }
    if (!Object.keys(this.state.manifest).length && (!this.state.department || !this.state.category || (this.state.department === 'Operations' && !this.state.subDepartment))) { this.setState({ error: 'Choose department, Operations sub-department (if applicable) and category, or upload a completed CSV manifest.' }); return; }
    const failures: File[] = []; let completed = 0; let uploadedCount = 0;
    const pendingIndexEntries: { [url: string]: any } = {};
    this.setState({ uploading: true, error: '', message: '', uploadProgress: `Preparing ${files.length} files…` });
    for (const file of files) {
      const meta = this.state.manifest[file.name] || { department: this.state.department, subDepartment: this.state.subDepartment, category: this.state.category, description: this.state.description, tags: this.state.tags.join('; ') };
      if (!meta.department || DEPARTMENTS.indexOf(meta.department) < 0 || (!this.state.isSuperAdmin && this.state.allowedDepartments.indexOf(meta.department) < 0) || !meta.category || CATEGORIES.indexOf(meta.category) < 0 || (meta.department === 'Operations' && OPERATIONS.indexOf(meta.subDepartment) < 0)) { failures.push(file); completed++; this.setState({ uploadProgress: `${completed} of ${files.length} checked · ${file.name} needs valid manifest metadata` }); continue; }
      try {
        const root = this.props.repositoryFolder.replace(/\/$/, ''); let destination = root;
        await this.ensureFolder(destination); if (meta.department === 'Operations') { destination += '/Operations'; await this.ensureFolder(destination); destination += `/${meta.subDepartment}`; await this.ensureFolder(destination); } else { destination += `/${meta.department}`; await this.ensureFolder(destination); }
        destination += `/${meta.category}`; await this.ensureFolder(destination);
        const uploadUrl = this.api(`/web/GetFolderByServerRelativeUrl('${this.escapeOData(destination)}')/Files/add(url='${this.escapeOData(file.name)}',overwrite=false)`);
        const response = await this.request(uploadUrl, 'POST', file); if (!response.ok) throw new Error(`SharePoint upload returned ${response.status}`);
        const uploaded: any = await response.json(); const fileUrl = uploaded.ServerRelativeUrl || `${destination}/${file.name}`;
        pendingIndexEntries[fileUrl] = { department: meta.department, subDepartment: meta.subDepartment, category: meta.category, description: meta.description || '', tags: meta.tags || '', updated: new Date().toISOString() };
        uploadedCount++;
      } catch (_) { failures.push(file); }
      completed++; this.setState({ uploadProgress: `${completed} of ${files.length} processed · ${failures.length} failed` });
    }
    let indexWarning = '';
    if (uploadedCount > 0) {
      try {
        const index = await this.readIndex();
        Object.keys(pendingIndexEntries).forEach(url => { index[url] = pendingIndexEntries[url]; });
        await this.writeIndex(index);
      } catch (e) {
        indexWarning = ` Metadata index update failed (${e instanceof Error ? e.message : 'SharePoint error'}). Files are uploaded, but descriptions and tags may not be searchable until the index is repaired.`;
      }
    }
    this.setState({ uploading: false, failedFiles: failures, selectedFiles: failures, selectedFile: failures[0], message: `${uploadedCount} of ${files.length} files uploaded successfully.${failures.length ? ` ${failures.length} failed; use Retry failed files after checking their metadata or permissions.` : ''}${indexWarning}`, error: failures.length ? 'Some files could not be uploaded. Successful files have been retained and will not be retried.' : '', uploadProgress: '' });
    await this.loadFiles();
  }
  private async upload(): Promise<void> { return this.uploadBatch(); }
  private openPreview = async (file: IKnowledgeFile): Promise<void> => {
    this.setState({ previewFile: file, previewUrl: '', previewLoading: true, previewError: '', readerPages: [], readerHtml: '' });
    const ext = (file.Name.split('.').pop() || '').toLowerCase();
    try {
      if (ext === 'pdf') {
        const escaped = file.ServerRelativeUrl.replace(/'/g, "''");
        const response = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${escaped}')/$value`), 'GET');
        if (!response.ok) throw new Error(`Could not load this PDF (${response.status}).`);
        const buffer = await response.arrayBuffer();
        const importedPdf: any = pdfjsLib as any;
        const pdfjs: any = importedPdf && importedPdf.getDocument ? importedPdf : (importedPdf.default || importedPdf);
        if (!pdfjs || typeof pdfjs.getDocument !== 'function' || !pdfjs.GlobalWorkerOptions) throw new Error('The in-portal PDF reader could not initialise.');
        pdfjs.GlobalWorkerOptions.workerSrc = pdfjsWorker as any;
        const task: any = pdfjs.getDocument({ data: new Uint8Array(buffer), useSystemFonts: true, isEvalSupported: false, disableFontFace: false });
        const pdf: any = await task.promise;
        const article: string[] = [];
        const escape = (value: string): string => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
        for (let pageNo = 1; pageNo <= pdf.numPages; pageNo++) {
          const page = await pdf.getPage(pageNo);
          const content = await page.getTextContent();
          const rows = (content.items || []).filter((item: any) => item.str && String(item.str).trim()).map((item: any) => ({ text: String(item.str).replace(/\s+/g, ' ').trim(), x: Number(item.transform && item.transform[4] || 0), y: Number(item.transform && item.transform[5] || 0), h: Math.abs(Number(item.height || 10)) })).sort((a: any,b: any) => Math.abs(b.y-a.y)>2.5 ? b.y-a.y : a.x-b.x);
          const lines: any[] = [];
          rows.forEach((item: any) => { const line = lines.find((candidate: any) => Math.abs(candidate.y-item.y) <= Math.max(2.5,item.h*.28)); if (!line) lines.push({y:item.y,h:item.h,text:item.text}); else line.text += `${line.text.endsWith('-')?'':' '}${item.text}`; });
          lines.sort((a: any,b: any)=>b.y-a.y);
          const textLines: string[] = []; let previousY: number | undefined;
          lines.forEach((line: any)=>{const text=String(line.text).replace(/\s+/g,' ').trim();if(!text)return;const starts=/^(?:Q\d+\.|[-•●▪]|First Call:|Discovery Meetings:|Questions\/Objections)/i.test(text);const gap=previousY===undefined?999:Math.abs(previousY-line.y);if(!starts&&textLines.length&&gap<=15&&!/[.!?:]$/.test(textLines[textLines.length-1]))textLines[textLines.length-1]+=` ${text}`;else textLines.push(text);previousY=line.y;});
          if (!textLines.length || (pageNo===1 && textLines.length<=3 && textLines.join(' ').length<90)) continue;
          const heading = textLines.find((line: string)=>line.length<90 && !/^[-•●▪]/.test(line)) || `Section ${pageNo}`;
          const visualOnly = textLines.length<=3 || (textLines.length<=5 && textLines.join(' ').length<150);
          if (visualOnly) {
            const viewport = page.getViewport({scale:1.45}); const canvas = document.createElement('canvas'); canvas.width=Math.ceil(viewport.width); canvas.height=Math.ceil(viewport.height);
            const ctx = canvas.getContext('2d'); if (!ctx) throw new Error(`Could not render page ${pageNo}.`);
            await page.render({canvasContext:ctx,viewport}).promise;
            const data=ctx.getImageData(0,0,canvas.width,canvas.height).data; let minX=canvas.width,minY=canvas.height,maxX=0,maxY=0;
            for(let y=0;y<canvas.height;y+=3) for(let x=0;x<canvas.width;x+=3){const i=(y*canvas.width+x)*4;if(data[i]<242||data[i+1]<242||data[i+2]<242){minX=Math.min(minX,x);minY=Math.min(minY,y);maxX=Math.max(maxX,x);maxY=Math.max(maxY,y);}}
            minX=Math.max(0,minX-24);minY=Math.max(0,minY-24);maxX=Math.min(canvas.width,maxX+24);maxY=Math.min(canvas.height,maxY+24);
            const crop=document.createElement('canvas');crop.width=Math.max(1,maxX-minX);crop.height=Math.max(1,maxY-minY);const cctx=crop.getContext('2d');if(cctx){cctx.fillStyle='#fff';cctx.fillRect(0,0,crop.width,crop.height);cctx.drawImage(canvas,minX,minY,crop.width,crop.height,0,0,crop.width,crop.height);article.push(`<section class="adminKnowledgeSection"><h2>${escape(heading)}</h2><figure><img src="${crop.toDataURL('image/jpeg',.91)}" alt="${escape(heading)}"/><figcaption>${escape(heading)}</figcaption></figure></section>`);}
            canvas.width=0;crop.width=0;continue;
          }
          const blocks:string[]=[];let bullets:string[]=[];const flush=()=>{if(bullets.length){blocks.push(`<ul>${bullets.map(v=>`<li>${escape(v)}</li>`).join('')}</ul>`);bullets=[];}};
          textLines.forEach((line:string,index:number)=>{if(/^[-•●▪]\s*/.test(line)){bullets.push(line.replace(/^[-•●▪]\s*/,''));return;}flush();if(/^(Q\d+\.|First Call:|Discovery Meetings:|Questions\/Objections)/i.test(line))blocks.push(`<h3>${escape(line)}</h3>`);else if(line.length<65&&!/[.!?]$/.test(line)&&index<3)blocks.push(`<h2>${escape(line.replace(/:$/,''))}</h2>`);else blocks.push(`<p>${escape(line)}</p>`);});flush();article.push(`<section class="adminKnowledgeSection">${blocks.join('')}</section>`);
        }
        this.setState({ readerHtml: article.join(''), readerPages: [], previewLoading: false });
      } else if (['docx','doc','pptx','ppt','xlsx','xls'].indexOf(ext) >= 0) {
        const escaped = file.ServerRelativeUrl.replace(/'/g, "''");
        const response = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${escaped}')/ListItemAllFields?$select=UniqueId`), 'GET');
        if (!response.ok) throw new Error(`Could not prepare this Office document (${response.status}).`);
        const item = await response.json(); const uniqueId = String(item.UniqueId || '').replace(/[{}]/g, '');
        if (!uniqueId) throw new Error('SharePoint did not return a document identifier.');
        this.setState({ previewUrl: `${this.props.siteUrl}/_layouts/15/Doc.aspx?sourcedoc=%7B${uniqueId}%7D&action=embedview`, previewLoading: false });
      } else {
        this.setState({ previewUrl: file.ServerRelativeUrl, previewLoading: false });
      }
    } catch (error) { this.setState({ previewLoading: false, previewError: error instanceof Error ? error.message : 'Unable to open this document.' }); }
  };
  private closeReader = (): void => this.setState({ previewFile: undefined, previewUrl: '', previewError: '', readerPages: [], readerHtml: '' });
  private formatDate(value: string): string { return value ? new Date(value).toLocaleDateString() : '—'; }
  private toggleTag = (tag: string): void => { this.setState(state => ({ tags: state.tags.indexOf(tag) >= 0 ? state.tags.filter(t => t !== tag) : [...state.tags, tag] })); };
  private addCustomTag = (): void => { const tag = this.state.customTagInput.trim().replace(/\s+/g, ' '); if (!tag) return; if (tag.length > 40) { this.setState({ error: 'Tags must be 40 characters or fewer.' }); return; } const exists = this.state.tags.some(t => t.toLowerCase() === tag.toLowerCase()); this.setState(state => ({ tags: exists ? state.tags : [...state.tags, tag], customTagOptions: state.customTagOptions.some(t => t.toLowerCase() === tag.toLowerCase()) ? state.customTagOptions : [...state.customTagOptions, tag], customTagInput: '', error: '' })); };
  private toggleEditTag = (tag: string): void => { const tags = this.state.editTags.split(/[;,]/).map(t => t.trim()).filter(Boolean); const exists = tags.some(t => t.toLowerCase() === tag.toLowerCase()); const next = exists ? tags.filter(t => t.toLowerCase() !== tag.toLowerCase()) : [...tags, tag]; this.setState({ editTags: next.join('; ') }); };
  private addEditCustomTag = (): void => { const tag = this.state.customTagInput.trim().replace(/\s+/g, ' '); if (!tag || tag.length > 40) return; const tags = this.state.editTags.split(/[;,]/).map(t => t.trim()).filter(Boolean); if (!tags.some(t => t.toLowerCase() === tag.toLowerCase())) tags.push(tag); this.setState(state => ({ editTags: tags.join('; '), customTagInput: '', customTagOptions: state.customTagOptions.some(t => t.toLowerCase() === tag.toLowerCase()) ? state.customTagOptions : [...state.customTagOptions, tag] })); };
  private get scopedFiles(): IKnowledgeFile[] { return this.state.files; }
  private get departmentStats(): { name: string; count: number }[] { return DEPARTMENTS.map(name => ({ name, count: this.scopedFiles.filter(f => f.Department === name).length })).sort((a,b) => b.count-a.count); }
  private get categoryStats(): { name: string; count: number }[] { return CATEGORIES.map(name => ({ name, count: this.scopedFiles.filter(f => f.Category === name).length })).sort((a,b) => b.count-a.count); }
  private get operationsStats(): { name: string; count: number }[] { return OPERATIONS.map(name => ({ name, count: this.scopedFiles.filter(f => f.Department === 'Operations' && f.SubDepartment === name).length })).sort((a,b) => b.count-a.count); }
  private get visibleFiles(): IKnowledgeFile[] { const term = this.state.search.toLowerCase(); return this.scopedFiles.filter(f => f.Name.toLowerCase().indexOf(term) >= 0 && (!this.state.filterDepartment || f.Department === this.state.filterDepartment) && (!this.state.filterCategory || f.Category === this.state.filterCategory)); }
  private renderSettings(): React.ReactElement<any> {
    const update = (key: keyof IKaptureConfig, value: any) => this.setState(state => ({ config: { ...state.config, [key]: value } }));
    const collections = this.state.config.collections || [];
    const updateCollection = (index: number, patch: Partial<IKaptureCollection>) => update('collections', collections.map((c,i)=>i===index?{...c,...patch}:c));
    return <section className={styles.settingsPanel}>
      <div className={styles.sectionTitle}><div><span className={styles.kicker}>SUPER ADMIN · PLATFORM SETTINGS</span><h2>Employee Wiki configuration</h2><p>Manage Employee Wiki branding, homepage sections, curated collections, search and content presentation.</p></div><button className={styles.refresh} onClick={() => this.setState({ activeView: 'workspace' })}>← Back to workspace</button></div>
      {this.state.configLoading ? <div className={styles.empty}>Loading configuration…</div> : <div className={styles.settingsGrid}>
        <div className={styles.analyticsCard}><h3>Brand identity</h3><p>Shared visual identity for the Employee Wiki.</p>
          <label className={styles.field}>Primary brand colour<input type="color" value={this.state.config.primaryColor} onChange={e => update('primaryColor', e.target.value)} /></label>
          <label className={styles.field}>Accent colour<input type="color" value={this.state.config.accentColor} onChange={e => update('accentColor', e.target.value)} /></label>
          <label className={styles.field}>Logo image URL<input value={this.state.config.logoUrl} onChange={e => update('logoUrl', e.target.value)} placeholder="Optional HTTPS image URL" /></label>
          <label className={styles.field}>Portal font<select value={this.state.config.fontFamily} onChange={e => update('fontFamily', e.target.value)}><option>Segoe UI</option><option>Arial</option><option>Georgia</option><option>Trebuchet MS</option><option>Verdana</option></select></label>
        </div>
        <div className={styles.analyticsCard}><h3>Homepage content</h3><p>Control the employee-facing welcome area and homepage sections.</p>
          <label className={styles.field}>Hero heading<input value={this.state.config.heroTitle} onChange={e => update('heroTitle', e.target.value)} /></label>
          <label className={styles.field}>Hero description<textarea rows={3} value={this.state.config.heroSubtitle} onChange={e => update('heroSubtitle', e.target.value)} /></label>
          <label className={styles.field}>Hero text alignment<select value={this.state.config.heroAlignment} onChange={e => update('heroAlignment', e.target.value)}><option value="left">Left</option><option value="center">Centre</option></select></label>
          <label className={styles.field}>Hero eyebrow text<input value={this.state.config.heroEyebrow || ''} onChange={e => update('heroEyebrow', e.target.value)} /></label>
          <label className={styles.field}>Highlighted hero line<input value={this.state.config.heroHighlight || ''} onChange={e => update('heroHighlight', e.target.value)} /></label>
          <label className={styles.field}>Search placeholder<input value={this.state.config.searchPlaceholder || ''} onChange={e => update('searchPlaceholder', e.target.value)} /></label>
          <label className={styles.settingToggle}><input type="checkbox" checked={this.state.config.showTopics} onChange={e => update('showTopics', e.target.checked)} /> Show topic discovery</label>
          <label className={styles.settingToggle}><input type="checkbox" checked={this.state.config.showLatest} onChange={e => update('showLatest', e.target.checked)} /> Show latest knowledge</label>
          <label className={styles.settingToggle}><input type="checkbox" checked={this.state.config.showVideos} onChange={e => update('showVideos', e.target.checked)} /> Show Learning on Demand</label>
        </div>
        <div className={styles.analyticsCard}><h3>Homepage sections</h3><p>Control section visibility, headings, descriptions and the number of resources shown.</p>
          <label className={styles.settingToggle}><input type="checkbox" checked={this.state.config.showRecommendations !== false} onChange={e => update('showRecommendations', e.target.checked)} /> Show role-based recommendations</label>
          <label className={styles.field}>Recommendations heading<input value={this.state.config.recommendationHeading || ''} onChange={e => update('recommendationHeading', e.target.value)} /></label>
          <label className={styles.field}>Recommendations description<textarea rows={2} value={this.state.config.recommendationDescription || ''} onChange={e => update('recommendationDescription', e.target.value)} /></label>
          <label className={styles.field}>Collections section heading<input value={this.state.config.collectionHeading || ''} onChange={e => update('collectionHeading', e.target.value)} /></label>
          <label className={styles.field}>Latest knowledge heading<input value={this.state.config.latestHeading || ''} onChange={e => update('latestHeading', e.target.value)} /></label>
          <label className={styles.field}>Latest knowledge description<textarea rows={2} value={this.state.config.latestDescription || ''} onChange={e => update('latestDescription', e.target.value)} /></label>
          <label className={styles.field}>Latest resources to show<input type="number" min="1" max="20" value={this.state.config.latestLimit || 6} onChange={e => update('latestLimit', Math.max(1, Math.min(20, Number(e.target.value) || 6)))} /></label>
          <label className={styles.field}>Learning on Demand heading<input value={this.state.config.learningHeading || ''} onChange={e => update('learningHeading', e.target.value)} /></label>
          <label className={styles.field}>Learning on Demand description<textarea rows={2} value={this.state.config.learningDescription || ''} onChange={e => update('learningDescription', e.target.value)} /></label>
          <label className={styles.field}>Learning videos to show<input type="number" min="1" max="12" value={this.state.config.videoLimit || 4} onChange={e => update('videoLimit', Math.max(1, Math.min(12, Number(e.target.value) || 4)))} /></label>
        </div>
        <div className={styles.analyticsCard}><h3>Curated knowledge collections</h3><p>Manage the collection shortcuts shown in Employee Wiki. Document paths must be SharePoint server-relative paths.</p><p>Select documents from the repository below; the path list is retained for compatibility with existing collections.</p>
          {collections.map((c,i)=><div key={c.id} style={{border:'1px solid #e5e9ef',borderRadius:10,padding:12,display:'grid',gap:8}}><div style={{display:'flex',justifyContent:'space-between',alignItems:'center'}}><b>Collection {i+1}</b><button className={styles.refresh} onClick={()=>update('collections',collections.filter((_,n)=>n!==i))}>Remove</button></div><label className={styles.field}>Title<input value={c.title} onChange={e=>updateCollection(i,{title:e.target.value})}/></label><label className={styles.field}>Description<input value={c.description||''} onChange={e=>updateCollection(i,{description:e.target.value})}/></label><label className={styles.field}>Department (optional)<select value={c.department||''} onChange={e=>updateCollection(i,{department:e.target.value||undefined})}><option value="">All departments</option>{DEPARTMENTS.map(d=><option key={d} value={d}>{d}</option>)}</select></label><label className={styles.field}>Category (optional)<select value={c.category||''} onChange={e=>updateCollection(i,{category:e.target.value||undefined})}><option value="">All categories</option>{CATEGORIES.map(ca=><option key={ca} value={ca}>{ca}</option>)}</select></label><div className={styles.field}><span className={styles.fieldLabel}>Choose repository documents</span><div style={{maxHeight:220,overflowY:'auto',border:'1px solid #e2e8f0',borderRadius:8,padding:8,display:'grid',gap:6}}>{this.state.files.filter(f=>(!c.department||f.Department===c.department)&&(!c.category||f.Category===c.category)).map(f=><label key={f.ServerRelativeUrl} style={{display:'flex',gap:8,alignItems:'flex-start',fontSize:12}}><input type="checkbox" checked={(c.paths||[]).indexOf(f.ServerRelativeUrl)>=0} onChange={e=>updateCollection(i,{paths:e.target.checked?[...(c.paths||[]),f.ServerRelativeUrl]:(c.paths||[]).filter(p=>p!==f.ServerRelativeUrl)})}/><span>{f.DisplayTitle||f.Name}<small style={{display:'block',color:'#64748b'}}>{f.Department} · {f.Category}</small></span></label>)}</div><small>{(c.paths||[]).length} document path(s) selected</small></div><label className={styles.field}>Document paths (one per line)<textarea rows={2} value={(c.paths||[]).join('\n')} onChange={e=>updateCollection(i,{paths:e.target.value.split(/\r?\n/).map(v=>v.trim()).filter(Boolean)})}/></label><label className={styles.settingToggle}><input type="checkbox" checked={!!c.mustRead} onChange={e=>updateCollection(i,{mustRead:e.target.checked})}/> Mark as must-read</label></div>)}
          <button className={styles.refresh} onClick={()=>update('collections',[...collections,{id:`collection-${Date.now()}`,title:'New collection',description:'',paths:[],mustRead:false}])}>＋ Add collection</button>
        </div>
        <div className={styles.analyticsCard}><h3>Search synonyms</h3><p>Help employees find documents when they use alternative terms. Enter one mapping per line as: term = synonym 1, synonym 2.</p><textarea rows={8} value={this.state.synonymsText} onChange={e=>this.setState({synonymsText:e.target.value})} /></div>
        <div className={styles.settingsPreview}><span className={styles.kicker}>LIVE PREVIEW</span><div style={{ borderTop: `5px solid ${this.state.config.primaryColor}`, padding: 22, borderRadius: 12, background: '#f8fafc' }}><small style={{ color: this.state.config.primaryColor, fontWeight: 800 }}>INDOVANCE KNOWLEDGE HUB</small><h2 style={{ color: '#202938', margin: '10px 0' }}>{this.state.config.heroTitle}</h2><p style={{ color: '#64748b' }}>{this.state.config.heroSubtitle}</p><span style={{ display: 'inline-block', background: this.state.config.primaryColor, color: '#fff', padding: '8px 13px', borderRadius: 7 }}>Explore knowledge</span><div style={{display:'flex',gap:6,flexWrap:'wrap',marginTop:12}}>{collections.map(c=><span key={c.id} style={{padding:'5px 9px',borderRadius:16,background:'#fff',border:'1px solid #e2e8f0',fontSize:11}}>{c.title}</span>)}</div></div></div>
        <div className={styles.settingsActions}><button className={styles.primary} disabled={this.state.configSaving} onClick={this.saveAdminSettings}>{this.state.configSaving ? 'Publishing…' : 'Publish settings'}</button>{!!this.state.configMessage && <p>{this.state.configMessage}</p>}<small>Settings are stored in _KaptureConfig.json in the repository root. Only properties supported by the Employee Wiki have an immediate effect. SharePoint permissions govern who can publish them.</small></div>
      </div>}
    </section>;
  }
  public render(): React.ReactElement<IKaptureAdminProps> {
    const maxDept = Math.max(1, ...this.departmentStats.map(x => x.count));
    const maxCat = Math.max(1, ...this.categoryStats.map(x => x.count));
    const maxOps = Math.max(1, ...this.operationsStats.map(x => x.count));
    return <div className={styles.root} style={{ ['--kapture-primary' as any]: this.state.config.primaryColor, ['--kapture-accent' as any]: this.state.config.accentColor, fontFamily: this.state.config.fontFamily } as React.CSSProperties}>
      <div className={styles.topbar}><div className={styles.brandText}>{this.state.config.logoUrl ? <img src={this.state.config.logoUrl} alt="Indovance" style={{maxHeight:34,maxWidth:150,objectFit:'contain'}} /> : <strong className={styles.indovanceWordmark}>INDOVANCE</strong>}<span>KNOWLEDGE OPERATIONS</span></div><div className={styles.topSpacer} /><div className={styles.profile}><span className={styles.avatar}>{(this.props.displayName || 'A').charAt(0).toUpperCase()}</span><span><small>ADMINISTRATOR</small><strong>{this.props.displayName}</strong></span></div></div>
      <section className={styles.hero}><div className={styles.heroCopy}><div className={styles.eyebrow}>INDOVANCE · KNOWLEDGE OPERATIONS</div><h1>{this.state.config.heroTitle}</h1><p>{this.state.config.heroSubtitle}</p></div><div className={styles.heroArt}><div className={styles.heroStamp}><strong>INDOVANCE</strong><span>KNOWLEDGE HUB</span><i /></div></div></section>
      <div className={styles.sectionTitle}><div><span className={styles.kicker}>ADMIN WORKSPACE</span><h2>Knowledge operations</h2><p>Upload resources, monitor coverage and manage the knowledge repository.</p></div><button className={styles.refresh} onClick={() => this.loadFiles()}>↻ Refresh repository</button></div>
      {this.state.isSuperAdmin && <div className={styles.adminNav}><button className={this.state.activeView === 'settings' ? styles.navActive : ''} onClick={() => this.setState({ activeView: this.state.activeView === 'settings' ? 'workspace' : 'settings' })}>⚙ Platform settings <small>Super Admin</small></button><button className={this.state.activeView === 'insights' ? styles.navActive : ''} onClick={() => { this.setState({ activeView: 'insights' }); if (!this.state.feedbackItems.length) this.loadFeedbackInsights(); }}>▥ Feedback insights <small>Super Admin</small></button></div>}
      {this.state.message && <div className={styles.success}><b>✓</b>{this.state.message}</div>}{this.state.error && <div className={styles.error}><b>!</b>{this.state.error}</div>}
      {this.state.activeView === 'settings' && this.state.isSuperAdmin ? this.renderSettings() : this.state.activeView === 'insights' && this.state.isSuperAdmin ? this.renderInsights() : <><div className={styles.layout}>
        <section className={styles.uploadCard}><div className={styles.cardHead}><div className={styles.iconBadge}><span>↑</span></div><div><h3>Add to the knowledge base</h3><p>Share a useful resource with your colleagues.</p></div></div>
          <label className={styles.dropzone}><input id="kapture-admin-file" type="file" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.ppt,.pptx,.txt,.csv,.mp4,.mov,.wmv,.avi,.m4v,.webm" onChange={this.onFileChange} /><span className={styles.uploadGlyph}>⇧</span><strong>{this.state.selectedFiles.length ? `${this.state.selectedFiles.length} files selected` : 'Choose files to upload'}</strong><small>{this.state.selectedFiles.length ? `${this.state.selectedFiles.slice(0, 3).map(f => f.name).join(', ')}${this.state.selectedFiles.length > 3 ? ` and ${this.state.selectedFiles.length - 3} more` : ''}` : 'Select multiple documents or videos in one batch'}</small><em>Browse files</em></label>
          <div className={styles.formGrid}><label className={styles.field}>Department<select value={this.state.department} onChange={e => this.setState({ department: e.target.value, subDepartment: '' })}><option value="">Select department</option>{DEPARTMENTS.filter(d => this.state.isSuperAdmin || this.state.allowedDepartments.indexOf(d) >= 0).map(d => <option key={d} value={d}>{d}</option>)}</select></label>
            {this.state.department === 'Operations' && <label className={styles.field}>Operations sub-department<select value={this.state.subDepartment} onChange={e => this.setState({ subDepartment: e.target.value })}><option value="">Select sub-department</option>{OPERATIONS.map(d => <option key={d} value={d}>{d}</option>)}</select></label>}
            <label className={styles.field}>Document category<select value={this.state.category} onChange={e => this.setState({ category: e.target.value })}><option value="">Select category</option>{CATEGORIES.map(c => <option key={c} value={c}>{c}</option>)}</select></label>
            <label className={`${styles.field} ${styles.full}`}>Description <textarea rows={2} value={this.state.description} onChange={e => this.setState({ description: e.target.value })} placeholder="What is this resource about? (optional)" /></label>
            <div className={`${styles.field} ${styles.full}`}><span className={styles.fieldLabel}>Suggested tags <small>Select all that apply or add your own</small></span><div className={styles.tagPicker}>{[...TAG_OPTIONS, ...this.state.customTagOptions.filter(tag => TAG_OPTIONS.indexOf(tag) < 0)].map(tag => <button type="button" key={tag} className={`${styles.tagOption} ${this.state.tags.indexOf(tag) >= 0 ? styles.tagSelected : ''}`} onClick={() => this.toggleTag(tag)}>{this.state.tags.indexOf(tag) >= 0 ? '✓ ' : '+ '}{tag}</button>)}</div><div style={{display:'flex',gap:8,marginTop:9}}><input aria-label="Custom tag" value={this.state.customTagInput} onChange={e=>this.setState({customTagInput:e.target.value})} onKeyDown={e=>{if(e.key==='Enter'){e.preventDefault();this.addCustomTag();}}} placeholder="Add a custom tag…" style={{flex:1,minWidth:0,padding:'9px 11px',border:'1px solid #dbe1e8',borderRadius:8}}/><button type="button" className={styles.refresh} onClick={this.addCustomTag}>＋ Add tag</button></div>{this.state.tags.length>0&&<div style={{display:'flex',gap:6,flexWrap:'wrap',marginTop:8}}>{this.state.tags.map(tag=><button type="button" key={tag} className={`${styles.tagOption} ${styles.tagSelected}`} onClick={()=>this.toggleTag(tag)} title="Remove tag">{tag} ×</button>)}</div>}</div></div>
          <div style={{display:'flex',gap:10,flexWrap:'wrap',margin:'12px 0'}}><button type="button" className={styles.refresh} onClick={this.downloadManifestTemplate}>Download Excel-compatible CSV template</button><label className={styles.refresh} style={{cursor:'pointer'}}>Import completed manifest<input type="file" accept=".csv,text/csv" onChange={this.onManifestChange} style={{display:'none'}} /></label></div><small style={{display:'block',color:'#64748b',marginBottom:10}}>{Object.keys(this.state.manifest).length ? `Manifest loaded: ${Object.keys(this.state.manifest).length} filename mappings. Filenames must match exactly.` : 'Use common metadata for the whole batch, or import a CSV manifest (opens in Excel) for different metadata per file.'}</small><button className={styles.primary} disabled={this.state.uploading || !this.state.canUpload} onClick={() => this.upload()}>{this.state.uploading ? <><span className={styles.spinner} /> Uploading batch…</> : this.state.failedFiles.length ? `Retry ${this.state.failedFiles.length} failed files →` : `Upload ${this.state.selectedFiles.length || ''} files to repository →`}</button>
          {this.state.uploadProgress && <div style={{marginTop:12,padding:12,background:'#f1f5f9',borderRadius:8,color:'#334155'}}>{this.state.uploadProgress}</div>}<div className={styles.secureNote}><span>▣</span> Files are stored in SharePoint folders. Access remains governed by your organisation's permissions.</div>
        </section>
        <section className={styles.libraryCard}><div className={styles.libraryHead}><div><span className={styles.kicker}>YOUR CONTENT</span><h3>Repository documents</h3><p>Files stored in the knowledge repository. Select Edit metadata to update an existing document without re-uploading it.</p></div><div style={{display:'flex',alignItems:'center',gap:10}}>{this.state.isSuperAdmin && <button className={styles.refresh} disabled={this.state.metadataSaving || this.state.loading} onClick={this.reindexMissingMetadata}>↻ Re-index missing metadata</button>}<div className={styles.count}>{this.scopedFiles.length}<small>FILES</small></div></div></div>
          <div className={styles.searchBox}><span>⌕</span><input value={this.state.search} onChange={e => this.setState({ search: e.target.value, page: 1 })} placeholder="Search documents by name…" /></div><div style={{display:'flex',gap:8,margin:'10px 0',flexWrap:'wrap'}}><select aria-label="Filter department" value={this.state.filterDepartment} onChange={e=>this.setState({filterDepartment:e.target.value,page:1})}><option value="">All departments</option>{DEPARTMENTS.map(d=><option key={d} value={d}>{d}</option>)}</select><select aria-label="Filter category" value={this.state.filterCategory} onChange={e=>this.setState({filterCategory:e.target.value,page:1})}><option value="">All categories</option>{CATEGORIES.map(c=><option key={c} value={c}>{c}</option>)}</select></div>
          {this.state.loading ? <div className={styles.empty}>Loading repository…</div> : this.visibleFiles.length === 0 ? <div className={styles.empty}><span>▤</span><strong>{this.scopedFiles.length ? 'No matching documents' : 'Your knowledge library is ready'}</strong><small>{this.scopedFiles.length ? 'Try another search term.' : 'Your uploaded resources will appear here.'}</small></div> : <div className={styles.fileList}>{this.visibleFiles.slice((this.state.page-1)*this.state.pageSize,this.state.page*this.state.pageSize).map(file => <div className={styles.file} key={file.ServerRelativeUrl}><button type="button" className={styles.fileCardButton} onClick={()=>this.openPreview(file)} aria-label={`Open ${file.Name}`}><div className={styles.fileIcon}>{file.Name.toLowerCase().match(/\.(mp4|mov|wmv|avi|m4v|webm)$/) ? '▶' : 'DOC'}</div><div className={styles.fileInfo}><strong>{file.DisplayTitle || file.Name}</strong><span>{file.Name} · Modified {this.formatDate(file.TimeLastModified)} · {Math.max(1, Math.round(Number(file.Length || 0) / 1024))} KB</span></div></button><button type="button" className={styles.refresh} onClick={()=>this.beginEditMetadata(file)}>Edit metadata</button></div>)}</div>}
          {this.visibleFiles.length > this.state.pageSize && <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'12px 0'}}><span style={{fontSize:12,color:'#64748b'}}>Showing {(this.state.page-1)*this.state.pageSize+1}–{Math.min(this.state.page*this.state.pageSize,this.visibleFiles.length)} of {this.visibleFiles.length}</span><div style={{display:'flex',gap:8}}><button className={styles.refresh} disabled={this.state.page===1} onClick={()=>this.setState({page:this.state.page-1})}>Previous</button><button className={styles.refresh} disabled={this.state.page*this.state.pageSize>=this.visibleFiles.length} onClick={()=>this.setState({page:this.state.page+1})}>Next</button></div></div>}<div className={styles.libraryFoot}><span className={styles.liveDot} /> Repository contents loaded</div>
        </section>
      </div>
      <section className={styles.analytics}><div className={styles.analyticsHeading}><div><span className={styles.kicker}>REPOSITORY INSIGHTS</span><h2>Knowledge coverage</h2><p>Live counts calculated from each document’s repository folder path.</p></div><div className={styles.totalMetric}><strong>{this.scopedFiles.length}</strong><span>TOTAL DOCUMENTS</span></div></div><div className={styles.analyticsGrid}><div className={styles.analyticsCard}><h3>Documents by department</h3><p>Where organisational knowledge is currently stored</p>{this.departmentStats.map(item => <div className={styles.statRow} key={item.name}><div><span>{item.name}</span><b>{item.count}</b></div><div className={styles.barTrack}><i style={{ width: `${(item.count / maxDept) * 100}%` }} /></div></div>)}</div><div className={styles.analyticsCard}><h3>Documents by category</h3><p>Content mix across the repository</p>{this.categoryStats.map(item => <div className={styles.statRow} key={item.name}><div><span>{item.name}</span><b>{item.count}</b></div><div className={styles.barTrack}><i style={{ width: `${(item.count / maxCat) * 100}%` }} /></div></div>)}</div><div className={styles.analyticsCard}><h3>Operations capabilities</h3><p>Knowledge coverage across Operations sub-departments</p>{this.operationsStats.map(item => <div className={styles.statRow} key={item.name}><div><span>{item.name}</span><b>{item.count}</b></div><div className={styles.barTrack}><i style={{ width: `${(item.count / maxOps) * 100}%` }} /></div></div>)}</div></div><div className={styles.analyticsNote}>Department, sub-department and category counts are inferred from folder locations. Descriptions and selected tags are stored in a small application index file in the repository root.</div></section>
      </>}
      {this.state.editingFile && <div className={styles.readerShell} role="dialog" aria-modal="true" aria-label="Edit document metadata"><section className={styles.analyticsCard} style={{maxWidth:760,width:'calc(100% - 32px)',margin:'6vh auto',padding:24}}><div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:12}}><div><span className={styles.kicker}>REPOSITORY METADATA</span><h2 style={{margin:'6px 0'}}>Edit document details</h2><p style={{margin:0,color:'#64748b'}}>{this.state.editingFile.Name}</p></div><button className={styles.refresh} onClick={()=>this.setState({editingFile:undefined})}>Close ✕</button></div><div className={styles.settingsGrid} style={{marginTop:18}}><label className={styles.field}>Display title<input value={this.state.editTitle} onChange={e=>this.setState({editTitle:e.target.value})}/></label><label className={styles.field}>Department<select value={this.state.editDepartment} onChange={e=>this.setState({editDepartment:e.target.value,editSubDepartment:''})}><option value="">Select department</option>{DEPARTMENTS.filter(d=>this.state.isSuperAdmin||this.state.allowedDepartments.indexOf(d)>=0).map(d=><option key={d} value={d}>{d}</option>)}</select></label>{this.state.editDepartment==='Operations'&&<label className={styles.field}>Operations sub-department<select value={this.state.editSubDepartment} onChange={e=>this.setState({editSubDepartment:e.target.value})}><option value="">Select sub-department</option>{OPERATIONS.map(d=><option key={d} value={d}>{d}</option>)}</select></label>}<label className={styles.field}>Category<select value={this.state.editCategory} onChange={e=>this.setState({editCategory:e.target.value})}><option value="">Select category</option>{CATEGORIES.map(c=><option key={c} value={c}>{c}</option>)}</select></label><label className={`${styles.field} ${styles.full}`}>Description<textarea rows={3} value={this.state.editDescription} onChange={e=>this.setState({editDescription:e.target.value})}/></label><div className={`${styles.field} ${styles.full}`}><span className={styles.fieldLabel}>Tags <small>Select predefined tags or add your own</small></span><div className={styles.tagPicker}>{[...TAG_OPTIONS, ...this.state.customTagOptions.filter(tag => TAG_OPTIONS.indexOf(tag) < 0)].map(tag=>{const selected=this.state.editTags.split(/[;,]/).some(t=>t.trim().toLowerCase()===tag.toLowerCase());return <button type="button" key={tag} className={`${styles.tagOption} ${selected?styles.tagSelected:''}`} onClick={()=>this.toggleEditTag(tag)}>{selected?'✓ ':'＋ '}{tag}</button>;})}</div><div style={{display:'flex',gap:8,marginTop:9}}><input aria-label="Add custom metadata tag" value={this.state.customTagInput} onChange={e=>this.setState({customTagInput:e.target.value})} onKeyDown={e=>{if(e.key==='Enter'){e.preventDefault();this.addEditCustomTag();}}} placeholder="Add a custom tag…" style={{flex:1,minWidth:0,padding:'9px 11px',border:'1px solid #dbe1e8',borderRadius:8}}/><button type="button" className={styles.refresh} onClick={this.addEditCustomTag}>＋ Add tag</button></div><small>Selected: {this.state.editTags || 'No tags selected'}</small></div><label className={styles.settingToggle}><input type="checkbox" checked={this.state.editMustRead} onChange={e=>this.setState({editMustRead:e.target.checked})}/> Mark as must-read</label></div><div className={styles.settingsActions}><button className={styles.primary} disabled={this.state.metadataSaving} onClick={this.saveMetadata}>{this.state.metadataSaving?'Saving…':'Save metadata'}</button><small>Only _KaptureIndex.json is updated. The original SharePoint file and its path remain unchanged. Access is still governed by SharePoint permissions.</small></div></section></div>}
      {this.state.previewFile && <div className={styles.readerShell}><header className={styles.readerHeader}><button className={styles.refresh} onClick={this.closeReader}>← Back to repository</button><div><strong>{this.state.previewFile.Name}</strong><small>INDOVANCE KNOWLEDGE HUB · DOCUMENT READER</small></div><button className={styles.refresh} onClick={this.closeReader}>Close ✕</button></header><main className={styles.readerContent}>{this.state.previewLoading ? <div className={styles.empty}>Preparing your document…</div> : this.state.previewError ? <div className={styles.error}>{this.state.previewError}</div> : this.state.readerHtml ? <article className={styles.readerArticle} dangerouslySetInnerHTML={{ __html: this.state.readerHtml }} /> : this.state.readerPages.length ? <div className={styles.readerPdf}>{this.state.readerPages.map((src,index)=><section key={index}><span>PAGE {index+1} OF {this.state.readerPages.length}</span><img src={src} alt={`Original PDF page ${index+1}`} /></section>)}</div> : this.state.previewUrl ? <iframe title={this.state.previewFile.Name} src={this.state.previewUrl} /> : null}</main></div>}<footer className={styles.footer}><span>INDOVANCE <b>·</b> KNOWLEDGE OPERATIONS</span><span>Built for sharing what we know.</span></footer>
    </div>;
  }
}
