import * as React from 'react';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf';
import pdfjsWorker from 'pdfjs-dist/legacy/build/pdf.worker.entry';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { IKaptureAdminProps, IKnowledgeFile } from './IKaptureAdminProps';
import styles from './KaptureAdmin.module.scss';
import { renderKaptureKnowledge } from './KaptureKnowledgeRenderer';

const DEPARTMENTS: string[] = ['HR', 'Finance', 'Marketing', 'Sales', 'Training and Development', 'IT', 'BES', 'AI', 'Technology', 'Operations'];
const OPERATIONS: string[] = ['Land Survey', 'Land Development', 'Structural', 'Visual Engineering', 'Mechanical', 'Building Services', 'Construction Engineering', 'Water and Drainage', 'Energy and Utilities', 'Heavy Civil and Infra'];
const CATEGORIES: string[] = ['SOP', 'Policy', 'Standards', 'Training Material', 'Video & Recorded Sessions', 'Work Instructions', 'Guidelines', 'Templates & Forms', 'Project Reference', 'Technical Documentation', 'Work Order Form', 'Other'];
const TAG_OPTIONS: string[] = ['Process', 'Project', 'Client', 'Internal', 'Reference', 'Checklist', 'Guide', 'Template', 'CAD', 'BIM', 'Revit', 'AutoCAD', 'Structural', 'Mechanical', 'Quality', 'Delivery', 'Onboarding', 'Training', 'Best Practice', 'Lessons Learned', 'Troubleshooting', 'Safety', 'Compliance', 'Design', 'Engineering'];

interface IKaptureCollection { id: string; title: string; description?: string; paths?: string[]; department?: string; category?: string; mustRead?: boolean; }
interface IAccessPersonSuggestion { key: string; displayText: string; email: string; loginName?: string; }
interface ISharePointLibrary { Title: string; ServerRelativeUrl: string; }
interface ISharePointEntry { Name: string; ServerRelativeUrl: string; Length?: string; TimeLastModified?: string; }
interface IKaptureConfig { primaryColor: string; accentColor: string; heroTitle: string; heroSubtitle: string; logoUrl: string; showTopics: boolean; showLatest: boolean; showVideos: boolean; fontFamily: string; heroAlignment: string; heroEyebrow?: string; heroHighlight?: string; searchPlaceholder?: string; collectionHeading?: string; latestHeading?: string; latestDescription?: string; learningHeading?: string; learningDescription?: string; showRecommendations?: boolean; recommendationHeading?: string; recommendationDescription?: string; latestLimit?: number; videoLimit?: number; synonyms?: { [term: string]: string[] }; collections?: IKaptureCollection[]; departmentAdminConfidentialityManagement?: { enabled: boolean }; }
const DEFAULT_CONFIG: IKaptureConfig = { primaryColor: '#e33237', accentColor: '#f6d75b', heroTitle: 'Indovance Knowledge Hub', heroSubtitle: 'One place to capture, organise and share the knowledge that powers Indovance.', logoUrl: '', showTopics: true, showLatest: true, showVideos: true, fontFamily: 'Segoe UI', heroAlignment: 'left', heroEyebrow: 'INDOVANCE KNOWLEDGE HUB', heroHighlight: 'Find what moves you forward.', searchPlaceholder: 'What would you like to learn today?', collectionHeading: 'Explore collections', latestHeading: 'Recently added', latestDescription: 'The latest resources from across Indovance.', learningHeading: 'Learning on demand', learningDescription: 'Training videos and knowledge sessions from your colleagues.', showRecommendations: true, recommendationHeading: 'Recommended for your work', recommendationDescription: 'Knowledge selected to help you in your role.', latestLimit: 6, videoLimit: 4, synonyms: { leave: ['time off', 'absence', 'holiday'], 'work from home': ['wfh', 'remote work'] }, collections: [] };
interface IState {
  activeView: 'workspace' | 'settings' | 'insights'; accessFile?: IKnowledgeFile; accessLevel: 'Company-wide' | 'Restricted' | 'Leadership Only'; accessGroups: string[]; accessEmails: string; accessEmailQuery: string; accessEmailSuggestions: IAccessPersonSuggestion[]; accessEmailSearchLoading: boolean; accessEmailSearchError: string; selectedAccessPeople: IAccessPersonSuggestion[]; accessSaving: boolean; isSuperAdmin: boolean; allowedDepartments: string[]; canUpload: boolean; configLoading: boolean; configSaving: boolean; config: IKaptureConfig; configMessage: string; feedbackLoading: boolean; feedbackError: string; feedbackItems: any[]; feedbackSearch: string; feedbackDepartment: string; feedbackVote: string; articlePage: number; recentPage: number; customTagInput: string; customTagOptions: string[]; synonymsText: string;
  files: IKnowledgeFile[]; loading: boolean; uploading: boolean; editingFile?: IKnowledgeFile; editTitle: string; editDepartment: string; editSubDepartment: string; editCategory: string; editDescription: string; editTags: string; editMustRead: boolean; metadataSaving: boolean; message: string; error: string;
  selectedFile?: File; selectedFiles: File[]; failedFiles: File[]; uploadProgress: string; page: number; pageSize: number; previewFile?: IKnowledgeFile; previewUrl: string; previewLoading: boolean; previewError: string; readerPages: string[]; readerHtml: string; department: string; subDepartment: string; category: string; description: string; tags: string[]; search: string; filterDepartment: string; filterCategory: string; manifest: { [name: string]: { department: string; subDepartment: string; category: string; description: string; tags: string; displayTitle?: string; mustRead?: boolean; confidential?: boolean; confidentialityLevel?: 'Company-wide' | 'Restricted' | 'Leadership Only'; authorizedGroups?: string[]; authorizedEmails?: string[]; sourcePath?: string } };
  uploadDisplayTitle: string; uploadMustRead: boolean; uploadConfidentiality: 'Company-wide' | 'Restricted' | 'Leadership Only';
  sharePointImportOpen: boolean; sourceLibraries: ISharePointLibrary[]; sourceLibraryRoot: string; sourceCurrentPath: string; sourceFolders: ISharePointEntry[]; sourceFiles: ISharePointEntry[]; sourceLoading: boolean; sourceSelectedFiles: ISharePointEntry[]; sourceImporting: boolean; sourceImportProgress: string;
}

export default class KaptureAdmin extends React.Component<IKaptureAdminProps, IState> {
  constructor(props: IKaptureAdminProps) {
    super(props);
    this.state = { activeView: 'workspace', accessLevel: 'Company-wide', accessGroups: [], accessEmails: '', accessEmailQuery: '', accessEmailSuggestions: [], accessEmailSearchLoading: false, accessEmailSearchError: '', selectedAccessPeople: [], accessSaving: false, isSuperAdmin: false, allowedDepartments: [], canUpload: false, configLoading: true, configSaving: false, config: { ...DEFAULT_CONFIG }, configMessage: '', feedbackLoading: false, feedbackError: '', feedbackItems: [], feedbackSearch: '', feedbackDepartment: '', feedbackVote: '', articlePage: 1, recentPage: 1, customTagInput: '', customTagOptions: [], synonymsText: Object.keys(DEFAULT_CONFIG.synonyms || {}).map(k => `${k} = ${(DEFAULT_CONFIG.synonyms || {})[k].join(', ')}`).join('\n'), files: [], loading: true, uploading: false, editingFile: undefined, editTitle: '', editDepartment: '', editSubDepartment: '', editCategory: '', editDescription: '', editTags: '', editMustRead: false, metadataSaving: false, message: '', error: '', selectedFiles: [], failedFiles: [], uploadProgress: '', page: 1, pageSize: 8, previewUrl: '', previewLoading: false, previewError: '', readerPages: [], readerHtml: '', department: '', subDepartment: '', category: '', description: '', tags: [], search: '', filterDepartment: '', filterCategory: '', manifest: {}, uploadDisplayTitle: '', uploadMustRead: false, uploadConfidentiality: 'Company-wide', sharePointImportOpen: false, sourceLibraries: [], sourceLibraryRoot: '', sourceCurrentPath: '', sourceFolders: [], sourceFiles: [], sourceLoading: false, sourceSelectedFiles: [], sourceImporting: false, sourceImportProgress: '' };
  }
  private accessPeopleSearchTimer: number | undefined;
  public componentDidMount(): void { this.initialize(); }
  public componentWillUnmount(): void { if (this.accessPeopleSearchTimer !== undefined) window.clearTimeout(this.accessPeopleSearchTimer); }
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
      const configToSave = { ...this.state.config, departmentAdminConfidentialityManagement: { enabled: !!(this.state.config.departmentAdminConfidentialityManagement && this.state.config.departmentAdminConfidentialityManagement.enabled) }, synonyms: this.state.synonymsText.split(/\r?\n/).reduce((map: { [key: string]: string[] }, line: string) => { const parts = line.split('='); const term = (parts.shift() || '').trim(); const values = parts.join('=').split(',').map(v => v.trim()).filter(Boolean); if (term && values.length) map[term] = values; return map; }, {}) };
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
  private sharePointFileUrl(serverRelativeUrl: string): string {
    const origin = new URL(this.props.siteUrl).origin;
    return `${origin}${serverRelativeUrl.startsWith('/') ? serverRelativeUrl : `/${serverRelativeUrl}`}`;
  }
  private async ensureFolder(path: string): Promise<void> {
    const cleanPath = String(path || '').replace(/\\/g, '/').replace(/\/$/, '');
    if (!cleanPath) throw new Error('A SharePoint folder path is required.');
    const resourceLiteral = (value: string): string => encodeURIComponent(value.replace(/'/g, "''")).replace(/%2F/gi, '/');
    const modernFolderUrl = this.api(`/web/GetFolderByServerRelativePath(decodedUrl='${resourceLiteral(cleanPath)}')?$select=Name,ServerRelativeUrl`);
    const legacyFolderUrl = this.api(`/web/GetFolderByServerRelativeUrl('${this.escapeOData(cleanPath)}')?$select=Name,ServerRelativeUrl`);
    const modernCheck = await this.request(modernFolderUrl, 'GET');
    if (modernCheck.ok) return;
    const legacyCheck = await this.request(legacyFolderUrl, 'GET');
    if (legacyCheck.ok) return;
    if (modernCheck.status !== 404 && legacyCheck.status !== 404) {
      throw new Error(`Could not resolve repository folder '${cleanPath}' (ResourcePath ${modernCheck.status}; classic ${legacyCheck.status}).`);
    }

    // Create folders with the documented REST ResourcePath endpoint. AddUsingPath
    // is a CSOM method name; the REST folder collection exposes Folders/AddUsingPath.
    const siteRoot = new URL(this.props.siteUrl).pathname.replace(/\/$/, '');
    if (cleanPath.toLocaleLowerCase() === siteRoot.toLocaleLowerCase()) throw new Error(`The SharePoint site root '${siteRoot}' could not be resolved.`);
    const splitAt = cleanPath.lastIndexOf('/');
    const parent = splitAt > 0 ? cleanPath.substring(0, splitAt) : '';
    const name = cleanPath.substring(splitAt + 1);
    if (!parent || !name || (parent.length < siteRoot.length && parent.toLocaleLowerCase() !== siteRoot.toLocaleLowerCase())) throw new Error(`Cannot safely create SharePoint folder '${cleanPath}' outside the current site.`);
    await this.ensureFolder(parent);
    const addPathUrl = this.api(`/web/Folders/AddUsingPath(decodedurl='${resourceLiteral(cleanPath)}')`);
    const addPath = await this.request(addPathUrl, 'POST', JSON.stringify({}));
    if (!addPath.ok && addPath.status !== 409) {
      const addPathDetail = (await addPath.text()).slice(0, 300);
      const addLegacyUrl = this.api(`/web/GetFolderByServerRelativeUrl('${this.escapeOData(parent)}')/Folders/add('${this.escapeOData(name)}')`);
      const addLegacy = await this.request(addLegacyUrl, 'POST', JSON.stringify({}));
      if (!addLegacy.ok && addLegacy.status !== 409) {
        const addLegacyDetail = (await addLegacy.text()).slice(0, 300);
        throw new Error(`Could not create SharePoint folder '${cleanPath}' (AddUsingPath ${addPath.status}; parent Folders/add ${addLegacy.status}). ${addPathDetail} ${addLegacyDetail}`.trim());
      }
    }
    const verify = await this.request(modernFolderUrl, 'GET');
    if (!verify.ok) {
      const verifyLegacy = await this.request(legacyFolderUrl, 'GET');
      if (!verifyLegacy.ok) throw new Error(`SharePoint did not confirm folder '${cleanPath}' after creation (ResourcePath ${verify.status}; classic ${verifyLegacy.status}).`);
    }
  }

  private async copySharePointFile(sourcePath: string, targetPath: string): Promise<void> {
    const sourceUrl = this.sharePointFileUrl(sourcePath);
    const targetUrl = this.sharePointFileUrl(targetPath);
    // MoveCopyUtil uses decoded absolute URLs and safely handles spaces, ampersands,
    // apostrophes and other characters in real-world SharePoint filenames.
    const modernUrl = this.api('/SP.MoveCopyUtil.CopyFileByPath(overwrite=@a1)?@a1=false');
    const modern = await this.request(modernUrl, 'POST', JSON.stringify({
      srcPath: { DecodedUrl: sourceUrl },
      destPath: { DecodedUrl: targetUrl },
      options: { KeepBoth: false, ResetAuthorAndCreatedOnCopy: false, ShouldBypassSharedLocks: true }
    }));
    if (modern.ok) {
      const verify = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(targetPath)}')?$select=Name,Length,ServerRelativeUrl`), 'GET');
      if (verify.ok) return;
      throw new Error(`SharePoint accepted the copy request but the destination file could not be verified (${verify.status}).`);
    }

    // ResourcePath fallback handles file/folder names containing characters that
    // the legacy *ByServerRelativeUrl endpoints cannot address reliably.
    const resourceLiteral = (value: string): string => encodeURIComponent(value.replace(/'/g, "''")).replace(/%2F/gi, '/');
    const pathCopyUrl = this.api(`/web/GetFileByServerRelativePath(decodedUrl='${resourceLiteral(sourcePath)}')/CopyToUsingPath(DecodedUrl='${resourceLiteral(targetPath)}',bOverWrite=false)`);
    const pathCopy = await this.request(pathCopyUrl, 'POST');
    if (pathCopy.ok) {
      const verify = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(targetPath)}')?$select=Name,Length,ServerRelativeUrl`), 'GET');
      if (verify.ok) return;
      throw new Error(`SharePoint accepted the ResourcePath copy but destination verification returned ${verify.status}.`);
    }

    // Final compatibility fallback for older SharePoint REST implementations.
    const fallbackUrl = this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(sourcePath)}')/copyTo(strnewurl='${this.escapeOData(targetPath)}',boverwrite=false)`);
    const fallback = await this.request(fallbackUrl, 'POST');
    if (fallback.ok) {
      const verify = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(targetPath)}')?$select=Name,Length,ServerRelativeUrl`), 'GET');
      if (verify.ok) return;
      throw new Error(`SharePoint accepted the legacy copy but destination verification returned ${verify.status}.`);
    }
    let detail = '';
    try { detail = (await pathCopy.text()).slice(0, 500); } catch (_) { /* response body unavailable */ }
    throw new Error(`SharePoint copy failed (MoveCopyUtil ${modern.status}; ResourcePath ${pathCopy.status}; CopyTo ${fallback.status})${detail ? `: ${detail}` : '.'}`);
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
  // Confidential metadata is stored in individually permission-trimmed sidecar files.
  // The containing folder intentionally inherits repository permissions: SharePoint
  // tenants can return 404 when breakroleinheritance is invoked on a folder's
  // ListItemAllFields endpoint. Each JSON sidecar receives its own unique ACL below.
  private async secureMetadataFolder(): Promise<string> {
    const root = this.props.repositoryFolder.replace(/\/$/, '');
    const folder = `${root}/_KaptureSecureMetadata`;
    await this.ensureFolder(folder);
    const admins = await this.request(this.api(`/web/sitegroups/getbyname('Kapture Super Admins')?$select=Id`), 'GET');
    if (!admins.ok) throw new Error(`The Kapture Super Admins SharePoint group could not be verified (${admins.status}). Create or restore this group before importing confidential documents.`);
    return folder;
  }
  private async secureMetadataPath(filePath: string, createFolder: boolean = false): Promise<string> {
    const folder = createFolder ? await this.secureMetadataFolder() : `${this.props.repositoryFolder.replace(/\/$/, '')}/_KaptureSecureMetadata`;
    const bytes = new TextEncoder().encode(filePath.toLowerCase());
    if (!window.crypto || !window.crypto.subtle) throw new Error('Secure metadata requires a modern HTTPS browser with Web Crypto support.');
    const digest = await window.crypto.subtle.digest('SHA-256', bytes);
    const hash = Array.prototype.map.call(new Uint8Array(digest), (b: number) => ('00' + b.toString(16)).slice(-2)).join('');
    return `${folder}/${hash}.json`;
  }
  private async readSecureMetadata(filePath: string): Promise<{ path: string; record: any } | undefined> {
    const path = await this.secureMetadataPath(filePath, false);
    const response = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(path)}')/$value`), 'GET');
    if (response.status === 404) return undefined;
    if (response.status === 403) throw new Error('This document has protected metadata that your account is not authorised to manage. Ask a Kapture Super Admin.');
    if (!response.ok) throw new Error(`Could not read protected metadata (${response.status}).`);
    const value = JSON.parse(await response.text());
    return { path, record: value && typeof value === 'object' ? value : {} };
  }
  private async preflightSecureMetadata(): Promise<void> {
    const root = this.props.repositoryFolder.replace(/\/$/, '');
    const probeDocumentPath = `${root}/_KaptureSecureMetadataPreflight-${Date.now()}.json`;
    const probeRecord = { preflight: true, created: new Date().toISOString(), purpose: 'Verify protected metadata creation and item-level permissions before bulk import.' };
    let sidecarPath = '';
    try {
      await this.writeSecureMetadata(probeDocumentPath, probeRecord, 'Restricted', [], []);
      sidecarPath = await this.secureMetadataPath(probeDocumentPath, false);
      const removed = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(sidecarPath)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
      if (!removed.ok && removed.status !== 404) throw new Error(`Preflight metadata was secured but could not be removed (${removed.status}).`);
    } catch (error) {
      if (sidecarPath) {
        try { await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(sidecarPath)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' }); } catch (_) { /* best-effort cleanup */ }
      }
      throw new Error(`Confidential-import preflight failed. No source documents have been copied. ${error instanceof Error ? error.message : 'SharePoint could not create or secure the protected metadata test file.'}`);
    }
  }

  private async writeSecureMetadata(filePath: string, record: any, level: 'Company-wide' | 'Restricted' | 'Leadership Only', groups: string[], emails: string[]): Promise<void> {
    await this.secureMetadataFolder();
    const path = await this.secureMetadataPath(filePath, false);
    const exists = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(path)}')?$select=Name`), 'GET');
    const content = new Blob([JSON.stringify(record)], { type: 'application/json' });
    if (exists.ok) {
      const updated = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(path)}')/$value`), 'POST', content, { 'X-HTTP-Method': 'PUT', 'IF-MATCH': '*' });
      if (!updated.ok) throw new Error(`Could not update protected metadata (${updated.status}).`);
    } else if (exists.status === 404) {
      const folder = path.substring(0, path.lastIndexOf('/'));
      const fileName = path.substring(path.lastIndexOf('/') + 1);
      // REST file creation uses AddStubUsingPath (AddUsingPath is a CSOM API).
      // Create the stub, then write the JSON bytes using the documented $value PUT.
      const resourceLiteral = (value: string): string => encodeURIComponent(value.replace(/'/g, "''")).replace(/%2F/gi, '/');
      const modernUrl = this.api(`/web/GetFolderByServerRelativePath(decodedUrl='${resourceLiteral(folder)}')/Files/AddStubUsingPath(decodedUrl='${resourceLiteral(fileName)}')`);
      const modern = await this.request(modernUrl, 'POST');
      if (modern.ok) {
        const contentUrl = this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(path)}')/$value`);
        const write = await this.request(contentUrl, 'POST', content, { 'X-HTTP-Method': 'PUT', 'IF-MATCH': '*' });
        if (!write.ok) {
          try { await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(path)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' }); } catch (_) { /* best-effort cleanup */ }
          const detail = (await write.text()).slice(0, 300);
          throw new Error(`SharePoint created the protected metadata stub but could not write its contents (${write.status}). ${detail}`.trim());
        }
      } else {
        const modernDetail = (await modern.text()).slice(0, 400);
        // Documented classic REST file creation is the fallback when the
        // ResourcePath stub endpoint is unavailable.
        const legacyUrl = this.api(`/web/GetFolderByServerRelativeUrl('${this.escapeOData(folder)}')/Files/add(url='${this.escapeOData(fileName)}',overwrite=true)`);
        const legacy = await this.request(legacyUrl, 'POST', content);
        if (!legacy.ok) {
          const legacyDetail = (await legacy.text()).slice(0, 400);
          throw new Error(`Could not create protected metadata. ResourcePath AddStubUsingPath returned ${modern.status}; classic Files/add returned ${legacy.status}. Folder: ${folder}. ${modernDetail} ${legacyDetail}`.trim());
        }
      }
      const verify = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(path)}')?$select=Name,ServerRelativeUrl,Length`), 'GET');
      if (!verify.ok) throw new Error(`SharePoint accepted protected metadata creation but verification returned ${verify.status}.`);
      const verifiedFile: any = await verify.json();
      if (Number(verifiedFile.Length || 0) !== content.size) throw new Error(`Protected metadata file length verification failed (expected ${content.size} bytes, found ${Number(verifiedFile.Length || 0)}).`);
    } else throw new Error(`Could not check protected metadata (${exists.status}).`);
    await this.applyPermissionsToItem(path, level, groups, emails);
  }
  private async applyPermissionsToItem(serverRelativeUrl: string, level: 'Company-wide' | 'Restricted' | 'Leadership Only', groups: string[], emails: string[]): Promise<void> {
    const itemBase = this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(serverRelativeUrl)}')/ListItemAllFields`);
    const itemResponse = await this.request(`${itemBase}?$select=Id,HasUniqueRoleAssignments`, 'GET');
    if (!itemResponse.ok) throw new Error(`Could not read SharePoint permissions (${itemResponse.status}).`);
    const item: any = await itemResponse.json();
    if (level === 'Company-wide') {
      if (item.HasUniqueRoleAssignments) {
        const reset = await this.request(`${itemBase}/resetroleinheritance()`, 'POST', JSON.stringify({}));
        if (!reset.ok) throw new Error(`Could not restore inherited access (${reset.status}).`);
      }
      return;
    }
    const currentResponse = await this.request(this.api('/web/currentuser?$select=Id'), 'GET');
    if (!currentResponse.ok) throw new Error('Could not identify the current SharePoint administrator.');
    const current: any = await currentResponse.json();
    if (!item.HasUniqueRoleAssignments) {
      const broken = await this.request(`${itemBase}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`, 'POST', JSON.stringify({}));
      if (!broken.ok) throw new Error(`Could not create unique permissions (${broken.status}).`);
    } else {
      const assignmentsResponse = await this.request(`${itemBase}/roleassignments?$select=PrincipalId`, 'GET');
      if (!assignmentsResponse.ok) throw new Error(`Could not inspect existing permissions (${assignmentsResponse.status}).`);
      const assignments: any = await assignmentsResponse.json();
      for (const assignment of (assignments.value || [])) {
        if (Number(assignment.PrincipalId) === Number(current.Id)) continue;
        const removed = await this.request(`${itemBase}/roleassignments/getbyprincipalid(${assignment.PrincipalId})`, 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
        if (!removed.ok && removed.status !== 404) throw new Error(`Could not remove an existing permission (${removed.status}).`);
      }
    }
    const allGroups = Array.from(new Set(groups.concat(['Kapture Super Admins'])));
    for (const groupName of allGroups) {
      const groupResponse = await this.request(this.api(`/web/sitegroups/getbyname('${this.escapeOData(groupName)}')?$select=Id,Title`), 'GET');
      if (!groupResponse.ok) throw new Error(`SharePoint group '${groupName}' was not found. Create it and retry.`);
      const group: any = await groupResponse.json();
      const roleId = groupName === 'Kapture Super Admins' ? 1073741829 : 1073741826;
      const added = await this.request(`${itemBase}/roleassignments/addroleassignment(principalid=${group.Id},roledefid=${roleId})`, 'POST', JSON.stringify({}));
      if (!added.ok) throw new Error(`Could not grant ${groupName} access (${added.status}).`);
    }
    for (const email of emails) {
      const ensured = await this.request(this.api('/web/ensureuser'), 'POST', JSON.stringify({ logonName: `i:0#.f|membership|${email}` }));
      if (!ensured.ok) throw new Error(`SharePoint could not resolve employee '${email}' (${ensured.status}).`);
      const person: any = await ensured.json();
      const added = await this.request(`${itemBase}/roleassignments/addroleassignment(principalid=${person.Id},roledefid=1073741826)`, 'POST', JSON.stringify({}));
      if (!added.ok) throw new Error(`Could not grant access to ${email} (${added.status}).`);
    }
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
      if (!folder.Name || folder.Name === 'Forms' || folder.Name === '_KaptureSecureMetadata' || !folder.ServerRelativeUrl) continue;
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
      const files: IKnowledgeFile[] = (await Promise.all(allItems.filter((item: any) => item.ServerRelativeUrl && item.ServerRelativeUrl.indexOf(prefix) === 0).map(async (item: any) => {
        const parent = String(item.ServerRelativeUrl).substring(0, String(item.ServerRelativeUrl).lastIndexOf('/'));
        const relative = parent.substring(prefix.length).split('/').filter(Boolean);
        const department = relative[0] || '';
        const subDepartment = department === 'Operations' ? (relative[1] || '') : '';
        const category = department === 'Operations' ? (relative[2] || '') : (relative[1] || '');
        let extra = index[item.ServerRelativeUrl] || {};
        try { const secure = await this.readSecureMetadata(item.ServerRelativeUrl); if (secure) extra = secure.record || {}; } catch (_) { /* The shared index remains the fallback for ordinary documents. */ }
        return { Name: item.Name, ServerRelativeUrl: item.ServerRelativeUrl, Length: String(item.Length || 0), TimeLastModified: item.TimeLastModified || '', Department: extra.department || department, SubDepartment: extra.subDepartment || subDepartment, Category: extra.category || category, Tags: Array.isArray(extra.tags) ? extra.tags.join('; ') : (extra.tags || ''), Description: extra.description || '', DisplayTitle: extra.displayTitle || '', MustRead: !!extra.mustRead } as IKnowledgeFile;
      }))).filter((f: IKnowledgeFile) => DEPARTMENTS.indexOf(f.Department || '') >= 0);
      const discoveredTags: string[] = []; Object.keys(index).forEach(path => { const raw = index[path] && index[path].tags; (Array.isArray(raw) ? raw : String(raw || '').split(';')).forEach((value: string) => { const tag = String(value || '').trim(); if (tag && TAG_OPTIONS.indexOf(tag) < 0 && discoveredTags.indexOf(tag) < 0) discoveredTags.push(tag); }); });
      this.setState({ files, customTagOptions: discoveredTags, loading: false });
    } catch (e) { this.setState({ loading: false, error: e instanceof Error ? e.message : 'Unable to load repository documents.' }); }
  }
  private openAccessManagement = async (file: IKnowledgeFile): Promise<void> => {
    if (!this.state.isSuperAdmin && !(this.state.config.departmentAdminConfidentialityManagement && this.state.config.departmentAdminConfidentialityManagement.enabled && this.state.allowedDepartments.indexOf(file.Department || '') >= 0)) { this.setState({ error: 'You are not authorised to manage confidentiality for this document.' }); return; }
    this.setState({ accessFile: file, accessLevel: 'Company-wide', accessGroups: [], accessEmails: '', accessEmailQuery: '', accessEmailSuggestions: [], accessEmailSearchLoading: false, accessEmailSearchError: '', selectedAccessPeople: [], accessSaving: true, error: '', message: '' });
    try {
      const itemUrl = this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(file.ServerRelativeUrl)}')/ListItemAllFields?$select=HasUniqueRoleAssignments`);
      const itemResponse = await this.request(itemUrl, 'GET');
      if (!itemResponse.ok) throw new Error(`Could not inspect current document access (${itemResponse.status}).`);
      const item: any = await itemResponse.json();
      if (!item.HasUniqueRoleAssignments) { this.setState({ accessSaving: false }); return; }
      const rolesResponse = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(file.ServerRelativeUrl)}')/ListItemAllFields/roleassignments?$select=PrincipalId,Member/Title,Member/Email,Member/PrincipalType&$expand=Member`), 'GET');
      if (!rolesResponse.ok) throw new Error(`Could not read the document's existing authorised audience (${rolesResponse.status}).`);
      const roles: any = await rolesResponse.json();
      const groups: string[] = [];
      const people: IAccessPersonSuggestion[] = [];
      (roles.value || []).forEach((assignment: any) => {
        const member = assignment.Member || {};
        const title = String(member.Title || '').trim();
        const email = String(member.Email || '').trim().toLowerCase();
        if (!title || title === 'Kapture Super Admins') return;
        if (Number(member.PrincipalType) === 1 || email.indexOf('@') > 0) {
          if (email.indexOf('@') > 0 && !people.some(p => p.email === email)) people.push({ key: String(assignment.PrincipalId || email), displayText: title, email, loginName: email });
        } else if (groups.indexOf(title) < 0) groups.push(title);
      });
      const leadershipOnly = groups.length === 1 && groups[0] === 'Kapture Leadership' && people.length === 0;
      this.setState({ accessLevel: leadershipOnly ? 'Leadership Only' : 'Restricted', accessGroups: leadershipOnly ? [] : groups, selectedAccessPeople: people, accessSaving: false });
    } catch (error) {
      this.setState({ accessSaving: false, error: error instanceof Error ? error.message : 'Could not load current document permissions.' });
    }
  };
  private searchAccessPeople = (query: string): void => {
    this.setState({ accessEmailQuery: query, accessEmailSuggestions: [], accessEmailSearchError: '' });
    if (this.accessPeopleSearchTimer !== undefined) window.clearTimeout(this.accessPeopleSearchTimer);
    const searchText = query.trim();
    if (searchText.length < 2) { this.setState({ accessEmailSearchLoading: false }); return; }
    this.setState({ accessEmailSearchLoading: true });
    this.accessPeopleSearchTimer = window.setTimeout(async () => {
      try {
        const endpoint = this.api('/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser');
        const baseParams: any = {
          QueryString: searchText,
          MaximumEntitySuggestions: 10,
          AllowEmailAddresses: true,
          AllowOnlyEmailAddresses: false,
          PrincipalType: 1,
          PrincipalSource: 15,
          // SharePointGroupID is intentionally omitted. The REST endpoint rejects null for this non-nullable Int32 property.
          AllUrlZones: true,
          AllowMultipleEntities: false,
          Required: false,
          UrlZoneSpecified: false
        };
        const parsePeople = (payload: any): IAccessPersonSuggestion[] => {
          let rows: any = payload;
          if (rows && rows.d && rows.d.ClientPeoplePickerSearchUser !== undefined) rows = rows.d.ClientPeoplePickerSearchUser;
          else if (rows && rows.ClientPeoplePickerSearchUser !== undefined) rows = rows.ClientPeoplePickerSearchUser;
          else if (rows && rows.value !== undefined) rows = rows.value;
          if (rows && rows.results !== undefined) rows = rows.results;
          if (typeof rows === 'string') { try { rows = JSON.parse(rows); } catch (_) { rows = []; } }
          if (!Array.isArray(rows)) return [];
          return rows.map((person: any) => {
            const data = person.EntityData || person.entityData || {};
            const key = String(person.Key || person.key || data.AccountName || data.accountName || '').trim();
            const description = String(person.Description || person.description || '').trim();
            const candidates = [data.Email, data.email, data.Mail, data.mail, data.AccountName, data.accountName, description, key.replace(/^i:0#\.f\|membership\|/i, '')];
            const email = String(candidates.find((v: any) => typeof v === 'string' && v.indexOf('@') > 0) || '').trim();
            const displayText = String(person.DisplayText || person.displayText || data.DisplayName || data.displayName || email || key).trim();
            return { key: key || email || displayText, displayText, email, loginName: key } as IAccessPersonSuggestion;
          }).filter((person: IAccessPersonSuggestion) => !!person.email && person.email.indexOf('@') > 0);
        };
        const runSearch = async (useSubstrateSearch: boolean): Promise<{ people: IAccessPersonSuggestion[]; status: number }> => {
          const params = { ...baseParams, UseSubstrateSearch: useSubstrateSearch };
          const response = await this.request(endpoint, 'POST', JSON.stringify({ queryParams: params }));
          if (!response.ok) {
            const detail = await response.text().catch(() => '');
            throw new Error(`SharePoint people search failed (${response.status})${detail ? ': ' + detail.substring(0, 240) : ''}`);
          }
          const payload: any = await response.json();
          return { people: parsePeople(payload), status: response.status };
        };
        let result = await runSearch(false);
        // In some Microsoft 365 tenants, the default people search does not
        // return directory users. Substrate search is the supported broader fallback.
        if (!result.people.length) result = await runSearch(true);
        if (this.state.accessEmailQuery === query) {
          this.setState({ accessEmailSuggestions: result.people, accessEmailSearchLoading: false, accessEmailSearchError: '' });
        }
      } catch (error) {
        if (this.state.accessEmailQuery === query) {
          this.setState({ accessEmailSuggestions: [], accessEmailSearchLoading: false, accessEmailSearchError: error instanceof Error ? error.message : 'SharePoint directory search failed. Please try again.' });
        }
      }
    }, 350);
  };
  private addAccessPerson = (person: IAccessPersonSuggestion): void => {
    const exists = this.state.selectedAccessPeople.some(p => p.email.toLowerCase() === person.email.toLowerCase());
    this.setState({ selectedAccessPeople: exists ? this.state.selectedAccessPeople : [...this.state.selectedAccessPeople, person], accessEmailQuery: '', accessEmailSuggestions: [], accessEmailSearchLoading: false, accessEmailSearchError: '' });
  };
  private removeAccessPerson = (email: string): void => {
    this.setState({ selectedAccessPeople: this.state.selectedAccessPeople.filter(p => p.email.toLowerCase() !== email.toLowerCase()) });
  };
  private applyDocumentAccess = async (): Promise<void> => {
    const file = this.state.accessFile;
    if (!file) return;
    if (!this.state.isSuperAdmin && !(this.state.config.departmentAdminConfidentialityManagement && this.state.config.departmentAdminConfidentialityManagement.enabled && this.state.allowedDepartments.indexOf(file.Department || '') >= 0)) { this.setState({ error: 'You are not authorised to manage confidentiality for this document.' }); return; }
    const level = this.state.accessLevel;
    const groups: string[] = level === 'Leadership Only' ? ['Kapture Leadership'] : [];
    const emails = Array.from(new Set([...this.state.selectedAccessPeople.map(p => p.email), ...this.state.accessEmails.split(/[;,\n]/).map(x => x.trim()).filter(Boolean)].map(x => x.toLowerCase())));
    if (level === 'Restricted' && !emails.length) { this.setState({ error: 'Select at least one authorised employee.' }); return; }
    this.setState({ accessSaving: true, error: '', message: '' });
    try {
      const index = await this.readIndex();
      const legacy = index[file.ServerRelativeUrl] || {};
      let protectedRecord: any = {};
      let sidecar: { path: string; record: any } | undefined;
      sidecar = await this.readSecureMetadata(file.ServerRelativeUrl); if (sidecar) protectedRecord = sidecar.record || {};
      const metadata = { ...legacy, ...protectedRecord, confidentialityLevel: level, authorizedGroups: groups, authorizedEmails: level === 'Company-wide' ? [] : emails, updated: new Date().toISOString(), updatedBy: this.props.displayName || 'Kapture Admin' };
      if (level !== 'Company-wide') {
        // Stage the sidecar under the Super-Admin-only metadata folder first. Only
        // after that protected copy exists do we remove the public index record.
        await this.writeSecureMetadata(file.ServerRelativeUrl, metadata, 'Company-wide', [], []);
        if (index[file.ServerRelativeUrl]) { delete index[file.ServerRelativeUrl]; await this.writeIndex(index); }
        const sidecarPath = await this.secureMetadataPath(file.ServerRelativeUrl, false);
        await this.applyPermissionsToItem(sidecarPath, level, groups, emails);
        await this.applyPermissionsToItem(file.ServerRelativeUrl, level, groups, emails);
      } else {
        // Restore document access first. Keep the sidecar restricted until the document
        // is confirmed company-wide, then publish its metadata back to the shared index.
        await this.applyPermissionsToItem(file.ServerRelativeUrl, 'Company-wide', [], []);
        if (sidecar) {
          const publicRecord = { ...sidecar.record, confidentialityLevel: 'Company-wide', authorizedGroups: [], authorizedEmails: [], updated: new Date().toISOString() };
          index[file.ServerRelativeUrl] = publicRecord;
          await this.writeIndex(index);
          const removed = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(sidecar.path)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
          if (!removed.ok && removed.status !== 404) throw new Error(`Document is company-wide, but its protected metadata sidecar could not be removed (${removed.status}).`);
        }
      }
      this.setState({ accessFile: undefined, accessSaving: false, message: level === 'Company-wide' ? `Company-wide access restored for ${file.Name}.` : `${level} permissions and protected metadata were applied to ${file.Name}.` });
      await this.loadFiles();
    } catch (error) {
      this.setState({ accessSaving: false, error: error instanceof Error ? error.message : 'SharePoint could not apply document confidentiality. Check the document and secure metadata folder permissions.' });
    }
  };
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
      const root = this.props.repositoryFolder.replace(/\/$/, '');
      let destinationFolder = root;
      if (department === 'Operations') { destinationFolder += '/Operations'; await this.ensureFolder(destinationFolder); destinationFolder += `/${this.state.editSubDepartment}`; await this.ensureFolder(destinationFolder); }
      else { destinationFolder += `/${department}`; await this.ensureFolder(destinationFolder); }
      destinationFolder += `/${category}`; await this.ensureFolder(destinationFolder);
      const targetPath = `${destinationFolder}/${file.Name}`;
      let finalPath = file.ServerRelativeUrl;
      if (targetPath !== file.ServerRelativeUrl) {
        const moveUrl = this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(file.ServerRelativeUrl)}')/moveto(newurl='${this.escapeOData(targetPath)}',flags=0)`);
        const moveResponse = await this.request(moveUrl, 'POST', JSON.stringify({}));
        if (!moveResponse.ok) throw new Error(`SharePoint could not move the file into ${category} (${moveResponse.status}). Check destination permissions and whether a file with the same name already exists.`);
        finalPath = targetPath;
      }
      const index = await this.readIndex(); const old = index[file.ServerRelativeUrl] || {};
      const updatedRecord = { ...old, displayTitle: this.state.editTitle.trim() || file.Name, department, subDepartment: department === 'Operations' ? this.state.editSubDepartment : '', category, description: this.state.editDescription.trim(), tags: this.state.editTags.split(/[;,]/).map(t => t.trim()).filter(Boolean), mustRead: this.state.editMustRead, updated: new Date().toISOString(), updatedBy: this.props.displayName || 'Kapture Admin' };
      const secure = await this.readSecureMetadata(file.ServerRelativeUrl);
      delete index[file.ServerRelativeUrl];
      if (secure) {
        const newPath = await this.secureMetadataPath(finalPath, true);
        if (newPath !== secure.path) {
          await this.writeSecureMetadata(finalPath, { ...secure.record, ...updatedRecord }, (secure.record.confidentialityLevel || 'Restricted') as any, secure.record.authorizedGroups || [], secure.record.authorizedEmails || []);
          const del = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(secure.path)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
          if (!del.ok && del.status !== 404) throw new Error(`Metadata was moved but the old secure sidecar could not be removed (${del.status}).`);
        } else {
          await this.writeSecureMetadata(finalPath, { ...secure.record, ...updatedRecord }, (secure.record.confidentialityLevel || 'Restricted') as any, secure.record.authorizedGroups || [], secure.record.authorizedEmails || []);
        }
      } else {
        index[finalPath] = updatedRecord;
        await this.writeIndex(index);
      }
      const updated = { ...file, ServerRelativeUrl: finalPath, Department: department, SubDepartment: department === 'Operations' ? this.state.editSubDepartment : '', Category: category, Description: this.state.editDescription.trim(), Tags: this.state.editTags.split(/[;,]/).map(t=>t.trim()).filter(Boolean).join('; '), DisplayTitle: this.state.editTitle.trim() || file.Name, MustRead: this.state.editMustRead };
      this.setState(state => ({ files: state.files.map(f => f.ServerRelativeUrl === file.ServerRelativeUrl ? updated : f), editingFile: undefined, metadataSaving: false, message: targetPath !== file.ServerRelativeUrl ? `${file.Name} moved to ${category}; metadata updated.` : `Metadata updated for ${file.Name}. The SharePoint file path was unchanged.` }));
    } catch (e) { this.setState({ metadataSaving: false, error: e instanceof Error ? e.message : 'Unable to update document metadata.' }); }
  };
  private migrateRestrictedMetadata = async (): Promise<void> => {
    if (!this.state.isSuperAdmin) return;
    if (!window.confirm('Move metadata for all documents with unique SharePoint permissions out of the shared index and into protected sidecars? This does not change document permissions.')) return;
    this.setState({ metadataSaving: true, error: '', message: '' });
    let migrated = 0;
    let skipped = 0;
    const failures: string[] = [];
    try {
      const index = await this.readIndex();
      for (const file of this.state.files) {
        const record = index[file.ServerRelativeUrl];
        if (!record || typeof record !== 'object') continue;
        try {
          const itemBase = this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(file.ServerRelativeUrl)}')/ListItemAllFields`);
          const itemResponse = await this.request(`${itemBase}?$select=HasUniqueRoleAssignments`, 'GET');
          if (!itemResponse.ok) throw new Error(`permission inspection ${itemResponse.status}`);
          const item: any = await itemResponse.json();
          if (!item.HasUniqueRoleAssignments) { skipped++; continue; }
          const rolesResponse = await this.request(`${itemBase}/roleassignments?$select=PrincipalId,Member/Title,Member/Email,Member/PrincipalType&$expand=Member`, 'GET');
          if (!rolesResponse.ok) throw new Error(`audience lookup ${rolesResponse.status}`);
          const roles: any = await rolesResponse.json();
          const groups: string[] = [];
          const emails: string[] = [];
          (roles.value || []).forEach((assignment: any) => {
            const member = assignment.Member || {};
            const title = String(member.Title || '').trim();
            const email = String(member.Email || '').trim().toLowerCase();
            if (!title || title === 'Kapture Super Admins') return;
            if (Number(member.PrincipalType) === 1 || email.indexOf('@') > 0) { if (email.indexOf('@') > 0 && emails.indexOf(email) < 0) emails.push(email); }
            else if (groups.indexOf(title) < 0) groups.push(title);
          });
          if (!groups.length && !emails.length) { skipped++; continue; }
          const level: 'Restricted' | 'Leadership Only' = groups.length === 1 && groups[0] === 'Kapture Leadership' && emails.length === 0 ? 'Leadership Only' : 'Restricted';
          const protectedRecord = { ...record, confidentialityLevel: level, authorizedGroups: groups, authorizedEmails: emails, migratedFromSharedIndex: true, updated: new Date().toISOString() };
          // First create a Super-Admin-only sidecar, then remove the public index entry,
          // then mirror the document's current audience onto the sidecar.
          await this.writeSecureMetadata(file.ServerRelativeUrl, protectedRecord, 'Company-wide', [], []);
          delete index[file.ServerRelativeUrl];
          await this.writeIndex(index);
          const sidecarPath = await this.secureMetadataPath(file.ServerRelativeUrl, false);
          await this.applyPermissionsToItem(sidecarPath, level, groups, emails);
          migrated++;
        } catch (error) {
          failures.push(`${file.Name}: ${error instanceof Error ? error.message : 'migration failed'}`);
        }
      }
      this.setState({ metadataSaving: false, message: `Confidential metadata migration finished. ${migrated} document(s) moved to protected metadata; ${skipped} document(s) skipped.${failures.length ? ` ${failures.length} document(s) need attention; see the error details.` : ''}`, error: failures.slice(0, 5).join(' | ') });
      await this.loadFiles();
    } catch (error) {
      this.setState({ metadataSaving: false, error: error instanceof Error ? error.message : 'Could not migrate confidential metadata.' });
    }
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
  private openSharePointImport = async (): Promise<void> => {
    if (!this.state.canUpload) { this.setState({ error: 'Your account is not assigned as a Kapture Super Admin or Department Admin.' }); return; }
    this.setState({ sharePointImportOpen: true, sourceLoading: true, sourceLibraries: [], sourceFolders: [], sourceFiles: [], sourceSelectedFiles: [], sourceCurrentPath: '', sourceLibraryRoot: '', error: '', message: '' });
    try {
      const response = await this.request(this.api('/web/lists?$select=Title,BaseTemplate,Hidden,RootFolder/ServerRelativeUrl&$expand=RootFolder'), 'GET');
      if (!response.ok) throw new Error(`SharePoint could not list document libraries (${response.status}).`);
      const data: any = await response.json();
      const libraries: ISharePointLibrary[] = (data.value || []).filter((item: any) => Number(item.BaseTemplate) === 101 && !item.Hidden && item.RootFolder && item.RootFolder.ServerRelativeUrl).map((item: any) => ({ Title: String(item.Title), ServerRelativeUrl: String(item.RootFolder.ServerRelativeUrl) })).sort((a: ISharePointLibrary, b: ISharePointLibrary) => a.Title.localeCompare(b.Title));
      if (!libraries.length) throw new Error('No document libraries are available to your account on this SharePoint site.');
      const preferred = libraries.find(l => /documents|shared documents/i.test(l.Title)) || libraries[0];
      this.setState({ sourceLibraries: libraries, sourceLibraryRoot: preferred.ServerRelativeUrl }, () => this.browseSourceFolder(preferred.ServerRelativeUrl));
    } catch (e) { this.setState({ sourceLoading: false, error: e instanceof Error ? e.message : 'Unable to connect to SharePoint document libraries.' }); }
  };
  private browseSourceFolder = async (path: string): Promise<void> => {
    this.setState({ sourceLoading: true, sourceCurrentPath: path, sourceFolders: [], sourceFiles: [] });
    try {
      const escaped = this.escapeOData(path); const base = `/web/GetFolderByServerRelativeUrl('${escaped}')`;
      const [folders, files] = await Promise.all([
        this.readPagedCollection(this.api(`${base}/Folders?$select=Name,ServerRelativeUrl`)),
        this.readPagedCollection(this.api(`${base}/Files?$select=Name,ServerRelativeUrl,Length,TimeLastModified`))
      ]);
      this.setState({ sourceFolders: folders.filter((f: any) => f.Name && f.Name !== 'Forms' && f.Name !== '_KaptureSecureMetadata' && f.ServerRelativeUrl), sourceFiles: files.filter((f: any) => f.Name && f.Name !== '_KaptureIndex.json' && !f.Name.startsWith('~$') && f.ServerRelativeUrl), sourceLoading: false });
    } catch (e) { this.setState({ sourceLoading: false, error: e instanceof Error ? e.message : 'Unable to browse this SharePoint folder.' }); }
  };
  private toggleSourceFile = (file: ISharePointEntry): void => {
    this.setState(state => ({ sourceSelectedFiles: state.sourceSelectedFiles.some(f => f.ServerRelativeUrl === file.ServerRelativeUrl) ? state.sourceSelectedFiles.filter(f => f.ServerRelativeUrl !== file.ServerRelativeUrl) : [...state.sourceSelectedFiles, file] }));
  };
  private selectAllSourceFolderFiles = async (): Promise<void> => {
    const path = this.state.sourceCurrentPath; if (!path) return;
    this.setState({ sourceLoading: true, sourceImportProgress: 'Finding files in this folder and its subfolders…' });
    try {
      const files: any[] = []; await this.collectFolderFiles(path, files);
      const clean = files.filter(f => f.ServerRelativeUrl && f.Name !== '_KaptureIndex.json' && !String(f.Name || '').startsWith('~$'));
      this.setState({ sourceSelectedFiles: clean, sourceLoading: false, sourceImportProgress: `${clean.length} files selected from this folder and its subfolders.` });
    } catch (e) { this.setState({ sourceLoading: false, sourceImportProgress: '', error: e instanceof Error ? e.message : 'Unable to select folder contents.' }); }
  };
  private importSelectedFromSharePoint = async (): Promise<void> => {
    const files = this.state.sourceSelectedFiles;
    const manifestKeys = Object.keys(this.state.manifest || {});
    const hasManifest = manifestKeys.length > 0;
    const canManageConfidentiality = this.state.isSuperAdmin || !!(this.state.config.departmentAdminConfidentialityManagement && this.state.config.departmentAdminConfidentialityManagement.enabled);
    if (!files.length) { this.setState({ error: 'Select one or more SharePoint documents to import.' }); return; }
    if (!this.state.canUpload) { this.setState({ error: 'Your account is not assigned as a Kapture Super Admin or Department Admin.' }); return; }

    const normalisePath = (value: string): string => {
      let decoded = String(value || '').replace(/\\/g, '/');
      try { decoded = decodeURIComponent(decoded); } catch (_) { /* SharePoint may already return a decoded path. */ }
      return decoded.normalize('NFC').replace(/^\/+|\/+$/g, '').toLocaleLowerCase();
    };
    const getMeta = (source: ISharePointEntry): any => {
      if (!hasManifest) return {
        department: this.state.department, subDepartment: this.state.subDepartment, category: this.state.category,
        description: this.state.description, tags: this.state.tags.join('; '), displayTitle: '', mustRead: this.state.uploadMustRead,
        confidentialityLevel: this.state.uploadConfidentiality, confidential: this.state.uploadConfidentiality !== 'Company-wide',
        authorizedEmails: this.state.selectedAccessPeople.map(p => p.email)
      };
      const fullPath = normalisePath(source.ServerRelativeUrl);
      const name = normalisePath(source.Name || '');
      const exact = this.state.manifest[`${fullPath}|||${name}`];
      if (exact) return exact;
      // SourcePath may be a folder path or full file path (site-relative or server-relative).
      // Prefer a path-specific mapping over a filename-only fallback.
      const suffixMatches = manifestKeys.filter(k => {
        const item = this.state.manifest[k]; const sp = normalisePath(item.sourcePath || '');
        // SourcePath may be an absolute server-relative file path, a folder path,
        // or a library-relative suffix. Compare absolute paths directly before
        // applying suffix matching; prepending '/' to an already-rooted path made
        // exact absolute manifest paths impossible to match.
        return sp && (fullPath === sp || fullPath.endsWith('/' + sp + '/' + name) || fullPath.endsWith('/' + sp));
      });
      if (suffixMatches.length === 1) return this.state.manifest[suffixMatches[0]];
      if (suffixMatches.length > 1) return undefined;
      // If the filename occurs only once in the manifest, its row is unambiguous
      // even if SharePoint returned a differently encoded URL. Do not restrict this
      // fallback to filename-only keys: a single SourcePath row is still unique.
      const candidates = manifestKeys.filter(k => k === name || k.endsWith('|||' + name));
      return candidates.length === 1 ? this.state.manifest[candidates[0]] : undefined;
    };

    const plan: Array<{ source: ISharePointEntry; meta: any; target: string; destination: string }> = [];
    const validationErrors: string[] = [];
    const plannedTargets: { [key: string]: boolean } = {};
    for (const source of files) {
      const meta = getMeta(source);
      if (!meta) { validationErrors.push(`${source.Name}: no unique Excel manifest match. Add a FileName row; use SourcePath when filenames repeat.`); continue; }
      if (!meta.department || DEPARTMENTS.indexOf(meta.department) < 0 || (!this.state.isSuperAdmin && this.state.allowedDepartments.indexOf(meta.department) < 0)) { validationErrors.push(`${source.Name}: missing, invalid or unauthorised Department.`); continue; }
      if (!meta.category || CATEGORIES.indexOf(meta.category) < 0) { validationErrors.push(`${source.Name}: missing or invalid Category.`); continue; }
      if (meta.department === 'Operations' && OPERATIONS.indexOf(meta.subDepartment) < 0) { validationErrors.push(`${source.Name}: valid Operations SubDepartment is required.`); continue; }
      const level = (meta.confidentialityLevel || (meta.confidential ? 'Restricted' : 'Company-wide')) as 'Company-wide' | 'Restricted' | 'Leadership Only';
      if (['Company-wide', 'Restricted', 'Leadership Only'].indexOf(level) < 0) { validationErrors.push(`${source.Name}: invalid ConfidentialityLevel.`); continue; }
      const emails: string[] = Array.from(new Set<string>((meta.authorizedEmails || []).map((v: string) => String(v).trim().toLowerCase()).filter(Boolean)));
      const invalidEmails = emails.filter(email => !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email));
      if (invalidEmails.length) { validationErrors.push(`${source.Name}: invalid AuthorizedEmails value(s): ${invalidEmails.join(', ')}.`); continue; }
      if (level !== 'Company-wide' && !canManageConfidentiality) { validationErrors.push(`${source.Name}: your account cannot assign confidentiality.`); continue; }
      if (level === 'Restricted' && !emails.length) { validationErrors.push(`${source.Name}: Restricted documents require AuthorizedEmails.`); continue; }
      if (level === 'Leadership Only' && !this.state.isSuperAdmin && !canManageConfidentiality) { validationErrors.push(`${source.Name}: Leadership Only requires confidentiality administration permission.`); continue; }
      const root = this.props.repositoryFolder.replace(/\/$/, ''); let destination = root;
      if (meta.department === 'Operations') destination += `/Operations/${meta.subDepartment}`;
      else destination += `/${meta.department}`;
      destination += `/${meta.category}`;
      const target = `${destination}/${source.Name}`;
      if (plannedTargets[target.toLocaleLowerCase()]) { validationErrors.push(`${source.Name}: more than one selected source maps to the same destination filename.`); continue; }
      plannedTargets[target.toLocaleLowerCase()] = true;
      plan.push({ source, meta: { ...meta, confidentialityLevel: level, confidential: level !== 'Company-wide', authorizedEmails: emails }, destination, target });
    }
    if (validationErrors.length) {
      this.setState({ error: `Pre-import validation stopped the batch. No files were copied. ${validationErrors.slice(0, 12).join(' ')}`, sourceImportProgress: `${validationErrors.length} validation issue(s) found.` });
      return;
    }

    try {
      this.setState({ sourceImporting: true, sourceImportProgress: `Validated ${plan.length} files. Preparing destination folders…`, error: '', message: '' });
      const root = this.props.repositoryFolder.replace(/\/$/, ''); await this.ensureFolder(root);
      // Ensure the sidecar folder and Super Admin group exist before copying.
      // Confidentiality is enforced on each sidecar file and each document, not
      // by breaking inheritance on the folder (which is unsupported in some tenants).
      if (plan.some(item => item.meta.confidentialityLevel !== 'Company-wide')) {
        await this.secureMetadataFolder();
        // Prove the protected sidecar can be created and secured before copying
        // any source documents. This prevents a repeat of a 62-file batch where
        // every copy is later rolled back because metadata creation returns 404.
        await this.preflightSecureMetadata();
      }
      const pending: { [url: string]: any } = {}; let imported = 0; let skipped = 0; const failures: string[] = []; const securityWarnings: string[] = [];
      for (let i = 0; i < plan.length; i++) {
        const item = plan[i]; const source = item.source; const meta = item.meta; const target = item.target;
        this.setState({ sourceImportProgress: `Importing ${i + 1} of ${plan.length}: ${source.Name}` });
        let copiedTarget = false;
        try {
          let folderPath = root;
          if (meta.department === 'Operations') { folderPath += '/Operations'; await this.ensureFolder(folderPath); folderPath += `/${meta.subDepartment}`; await this.ensureFolder(folderPath); }
          else { folderPath += `/${meta.department}`; await this.ensureFolder(folderPath); }
          folderPath += `/${meta.category}`; await this.ensureFolder(folderPath);
          const exists = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(target)}')?$select=Name`), 'GET');
          if (exists.ok) { skipped++; continue; }
          if (exists.status !== 404) throw new Error(`Could not check destination (${exists.status}).`);
          await this.copySharePointFile(source.ServerRelativeUrl, target);
          copiedTarget = true;
          const level = meta.confidentialityLevel as 'Company-wide' | 'Restricted' | 'Leadership Only';
          const groups: string[] = level === 'Leadership Only' ? ['Kapture Leadership'] : [];
          const emails: string[] = meta.authorizedEmails || [];
          const record: any = {
            department: meta.department, subDepartment: meta.department === 'Operations' ? meta.subDepartment : '', category: meta.category,
            description: meta.description || '', tags: meta.tags || '', displayTitle: (meta.displayTitle || '').trim() || source.Name,
            mustRead: !!meta.mustRead, confidential: level !== 'Company-wide', confidentialityLevel: level,
            authorizedGroups: groups, authorizedEmails: level === 'Company-wide' ? [] : emails,
            updated: new Date().toISOString(), updatedBy: this.props.displayName || 'Kapture Admin',
            importedFromSharePoint: true, sourceServerRelativeUrl: source.ServerRelativeUrl
          };
          if (level !== 'Company-wide') {
            await this.writeSecureMetadata(target, record, level, groups, emails);
            await this.applyPermissionsToItem(target, level, groups, emails);
          } else pending[target] = record;
          imported++;
        } catch (e) {
          failures.push(`${source.Name}: ${e instanceof Error ? e.message : 'Import failed'}`);
          if (copiedTarget && meta.confidential) {
            try {
              const sidecar = await this.secureMetadataPath(target, false);
              const sidecarDelete = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(sidecar)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
              if (!sidecarDelete.ok && sidecarDelete.status !== 404) securityWarnings.push(`${source.Name}: protected metadata cleanup returned ${sidecarDelete.status}.`);
            } catch (cleanupError) { securityWarnings.push(`${source.Name}: protected metadata cleanup could not be confirmed.`); }
            try {
              const documentDelete = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(target)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
              if (!documentDelete.ok && documentDelete.status !== 404) securityWarnings.push(`${source.Name}: document cleanup returned ${documentDelete.status}.`);
            } catch (cleanupError) { securityWarnings.push(`${source.Name}: document cleanup could not be confirmed.`); }
          }
        }
      }
      let indexWarning = '';
      if (Object.keys(pending).length) {
        try { const index = await this.readIndex(); Object.keys(pending).forEach(url => { index[url] = pending[url]; }); await this.writeIndex(index); }
        catch (indexError) { indexWarning = ` Metadata index update failed (${indexError instanceof Error ? indexError.message : 'SharePoint error'}); imported company-wide files may need re-indexing.`; }
      }
      this.setState({ sourceImporting: false, sourceImportProgress: '', sharePointImportOpen: securityWarnings.length > 0, sourceSelectedFiles: [], manifest: {}, message: `${imported} document(s) imported using ${hasManifest ? 'per-file Excel metadata' : 'the common metadata settings'}. ${skipped} duplicate(s) skipped.${failures.length ? ` ${failures.length} failed: ${failures.join(' ')}` : ''}${indexWarning}`, error: securityWarnings.length ? `SECURITY CHECK REQUIRED: SharePoint could not confirm cleanup for one or more confidential copies. Ask a Kapture Super Admin to inspect these destination files immediately. ${securityWarnings.join(' ')}` : (failures.length ? `Some documents were not imported: ${failures.join(' ')}` : '') });
      await this.loadFiles();
    } catch (e) { this.setState({ sourceImporting: false, sourceImportProgress: '', error: e instanceof Error ? e.message : 'SharePoint import failed.' }); }
  };
  private onFileChange = (event: React.ChangeEvent<HTMLInputElement>): void => { const files = event.target.files ? Array.prototype.slice.call(event.target.files) as File[] : []; const videoExtensions = ['mp4','m4v','mov','webm','ogv','avi','wmv','mkv','mpeg','mpg']; const allVideos = files.length > 0 && files.every(file => videoExtensions.indexOf((file.name.split('.').pop() || '').toLowerCase()) >= 0); this.setState({ selectedFiles: files, selectedFile: files[0], failedFiles: [], uploadDisplayTitle: files.length === 1 ? this.state.uploadDisplayTitle : '', category: allVideos ? 'Video & Recorded Sessions' : this.state.category, message: allVideos ? 'Video files detected. Category set to Video & Recorded Sessions; confirm department and sub-department before uploading.' : '', error: '' }); };
  private parseCsv(text: string): string[][] {
    const rows: string[][] = []; let row: string[] = []; let cell = ''; let quoted = false;
    for (let i = 0; i < text.length; i++) { const ch = text[i]; if (ch === '"' && quoted && text[i + 1] === '"') { cell += '"'; i++; } else if (ch === '"') quoted = !quoted; else if (ch === ',' && !quoted) { row.push(cell); cell = ''; } else if ((ch === '\n' || ch === '\r') && !quoted) { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cell); if (row.some(v => v.trim())) rows.push(row); row = []; cell = ''; } else cell += ch; }
    row.push(cell); if (row.some(v => v.trim())) rows.push(row); return rows;
  }
  private onManifestChange = async (event: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const file = event.target.files && event.target.files[0]; if (!file) return;
    try {
      const isExcel = /\.(xlsx|xls)$/i.test(file.name);
      let rows: any[][];
      if (isExcel) {
        const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        if (!firstSheet) throw new Error('The Excel manifest does not contain a worksheet.');
        rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, raw: false, defval: '' }) as any[][];
      } else rows = this.parseCsv(await file.text());
      if (rows.length < 2) throw new Error('The manifest has no document rows.');
      const headers = rows[0].map(h => String(h || '').trim().toLowerCase()); const col = (name: string) => headers.indexOf(name.toLowerCase());
      if (col('filename') < 0 || col('department') < 0 || col('category') < 0) throw new Error('Manifest must include FileName, Department and Category columns.');
      const splitValues = (value: any): string[] => String(value || '').split(/[;,\n]/).map(v => v.trim()).filter(Boolean);
      const manifest: any = {};
      rows.slice(1).forEach(r => {
        const value = (name: string): string => col(name) >= 0 ? String(r[col(name)] || '').trim() : '';
        let name = value('filename'); if (!name) return;
        try { name = decodeURIComponent(name); } catch (_) { /* Excel may already contain the decoded filename. */ }
        name = name.normalize('NFC');
        const confidentialValue = value('confidential').toLowerCase();
        const confidentialityLevel = value('confidentialitylevel') || ( /^(yes|true|1)$/i.test(confidentialValue) ? 'Restricted' : 'Company-wide' );
        if (!['Company-wide','Restricted','Leadership Only'].includes(confidentialityLevel)) throw new Error(`Invalid ConfidentialityLevel for ${name}.`);
        if (confidentialValue && !/^(yes|no|true|false|1|0)$/i.test(confidentialValue)) throw new Error(`Confidential must be Yes or No for ${name}.`);
        let sourcePath = value('sourcepath').replace(/\\/g, '/').replace(/^\/+|\/+$/g, '');
        try { sourcePath = decodeURIComponent(sourcePath); } catch (_) { /* Excel may already contain the decoded path. */ }
        const key = sourcePath ? `${sourcePath.toLocaleLowerCase()}|||${name.toLocaleLowerCase()}` : name.toLocaleLowerCase();
        if (manifest[key]) throw new Error(`Duplicate manifest mapping for ${name}${sourcePath ? ` at ${sourcePath}` : ''}.`);
        manifest[key] = {
          department: value('department'), subDepartment: value('subdepartment'), category: value('category'), description: value('description'), tags: value('tags'), displayTitle: value('displaytitle'), sourcePath,
          mustRead: /^(true|yes|1)$/i.test(value('mustread')), confidentialityLevel: confidentialityLevel as any, confidential: confidentialityLevel !== 'Company-wide',
          authorizedGroups: [], authorizedEmails: splitValues(value('authorizedemails'))
        };
      });
      this.setState({ manifest, message: `Loaded metadata for ${Object.keys(manifest).length} files from the ${isExcel ? 'Excel' : 'CSV'} manifest. Restricted rows require at least one authorised employee email.`, error: '' });
    } catch (e) { this.setState({ error: e instanceof Error ? e.message : 'Could not read manifest.' }); }
    event.target.value = '';
  };
  private downloadManifestTemplate = (): void => {
    const rows = [
      ['FileName','SourcePath','DisplayTitle','Department','SubDepartment','Category','Description','Tags','MustRead','ConfidentialityLevel','AuthorizedEmails'],
      ['Basics of weld symbols.docx','Kapture wiki/Mechanical','Basics of weld symbols','Operations','Mechanical','Training Material','Weld symbols reference','Mechanical; Training; Reference','Yes','Company-wide',''],
      ['Restricted-Work-Order.pdf','Kapture wiki/Mechanical/Mechanical drawing','Restricted Work Order','Operations','Mechanical','Work Order Form','Customer work order','Mechanical; Work Order','No','Restricted','employee@indovance.com']
    ];
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    sheet['!cols'] = [{wch:34},{wch:42},{wch:30},{wch:25},{wch:24},{wch:28},{wch:42},{wch:34},{wch:12},{wch:24},{wch:38}];
    XLSX.utils.book_append_sheet(workbook, sheet, 'Manifest');
    XLSX.writeFile(workbook, 'Kapture-SharePoint-Bulk-Import-Manifest.xlsx');
  };
  private async uploadBatch(): Promise<void> {
    const files = this.state.failedFiles.length ? this.state.failedFiles : this.state.selectedFiles;
    const canManageConfidentiality = this.state.isSuperAdmin || !!(this.state.config.departmentAdminConfidentialityManagement && this.state.config.departmentAdminConfidentialityManagement.enabled);
    if (!files.length) { this.setState({ error: 'Choose one or more files before uploading.' }); return; }
    if (!this.state.canUpload) { this.setState({ error: 'Your account is not assigned as a Kapture Super Admin or Department Admin.' }); return; }
    if (!Object.keys(this.state.manifest).length && (!this.state.department || !this.state.category || (this.state.department === 'Operations' && !this.state.subDepartment))) { this.setState({ error: 'Choose department, Operations sub-department (if applicable) and category, or upload a completed CSV manifest.' }); return; }
    const failures: File[] = []; const failureDetails: string[] = []; let completed = 0; let uploadedCount = 0;
    const pendingIndexEntries: { [url: string]: any } = {};
    this.setState({ uploading: true, error: '', message: '', uploadProgress: `Preparing ${files.length} files…` });
    for (const file of files) {
      const filenameKey = file.name.toLocaleLowerCase(); const manifestMatches = Object.keys(this.state.manifest).filter(k => k === filenameKey || k.endsWith(`|||${filenameKey}`)); const meta: any = this.state.manifest[filenameKey] || this.state.manifest[file.name] || (manifestMatches.length === 1 ? this.state.manifest[manifestMatches[0]] : undefined) || { department: this.state.department, subDepartment: this.state.subDepartment, category: this.state.category, description: this.state.description, tags: this.state.tags.join('; '), displayTitle: files.length === 1 ? this.state.uploadDisplayTitle : '', mustRead: this.state.uploadMustRead, confidentialityLevel: this.state.uploadConfidentiality, confidential: this.state.uploadConfidentiality !== 'Company-wide', authorizedGroups: [], authorizedEmails: this.state.selectedAccessPeople.map(p => p.email) };
      if (!meta.department || DEPARTMENTS.indexOf(meta.department) < 0 || (!this.state.isSuperAdmin && this.state.allowedDepartments.indexOf(meta.department) < 0) || !meta.category || CATEGORIES.indexOf(meta.category) < 0 || (meta.department === 'Operations' && OPERATIONS.indexOf(meta.subDepartment) < 0)) { failures.push(file); failureDetails.push(`${file.name}: missing or invalid department, sub-department or category.`); completed++; this.setState({ uploadProgress: `${completed} of ${files.length} checked · ${file.name} needs valid manifest metadata` }); continue; }
      if (meta.confidential && (!canManageConfidentiality || (meta.confidentialityLevel || 'Restricted') === 'Restricted' && !(meta.authorizedEmails || []).length || (meta.confidentialityLevel || 'Restricted') === 'Leadership Only' && !this.state.isSuperAdmin && !canManageConfidentiality)) { failures.push(file); failureDetails.push(`${file.name}: confidentiality requires permission to manage confidentiality and, for Restricted, at least one AuthorizedEmails value.`); completed++; this.setState({ uploadProgress: `${completed} of ${files.length} checked · ${file.name} is confidential and requires explicit authorised users/groups` }); continue; }
      let uploadedFileUrl = '';
      try {
        const root = this.props.repositoryFolder.replace(/\/$/, ''); let destination = root;
        await this.ensureFolder(destination); if (meta.department === 'Operations') { destination += '/Operations'; await this.ensureFolder(destination); destination += `/${meta.subDepartment}`; await this.ensureFolder(destination); } else { destination += `/${meta.department}`; await this.ensureFolder(destination); }
        destination += `/${meta.category}`; await this.ensureFolder(destination);
        const uploadUrl = this.api(`/web/GetFolderByServerRelativeUrl('${this.escapeOData(destination)}')/Files/add(url='${this.escapeOData(file.name)}',overwrite=false)`);
        const response = await this.request(uploadUrl, 'POST', file); if (!response.ok) throw new Error(`SharePoint upload returned ${response.status}`);
        const uploaded: any = await response.json(); const fileUrl = uploaded.ServerRelativeUrl || `${destination}/${file.name}`; uploadedFileUrl = fileUrl;
        const record: any = { department: meta.department, subDepartment: meta.subDepartment, category: meta.category, description: meta.description || '', tags: meta.tags || '', displayTitle: (meta.displayTitle || '').trim() || file.name, mustRead: !!meta.mustRead, confidential: !!meta.confidential, updated: new Date().toISOString(), updatedBy: this.props.displayName || 'Kapture Admin' };
        if (meta.confidential) {
          const groups: string[] = (meta.confidentialityLevel || 'Restricted') === 'Leadership Only' ? ['Kapture Leadership'] : [];
          const emails: string[] = Array.from(new Set<string>((meta.authorizedEmails || []).map((v: string) => String(v).trim().toLowerCase()).filter((v: string) => Boolean(v))));
          record['confidentialityLevel'] = meta.confidentialityLevel || 'Restricted';
          record['authorizedGroups'] = groups; record['authorizedEmails'] = emails;
          // Apply the document ACL and protected metadata before reporting success.
          await this.writeSecureMetadata(fileUrl, record, record['confidentialityLevel'], groups, emails);
          await this.applyPermissionsToItem(fileUrl, record['confidentialityLevel'], groups, emails);
        } else {
          pendingIndexEntries[fileUrl] = record;
        }
        uploadedCount++;
      } catch (uploadError) {
        // Fail closed: if a confidential upload could not be secured, remove the uploaded
        // document rather than leaving it under inherited company-wide folder access.
        if (uploadedFileUrl) {
          try {
            const sidecarPath = await this.secureMetadataPath(uploadedFileUrl, false);
            await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(sidecarPath)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
          } catch { /* Best-effort sidecar cleanup. */ }
          try {
            const removed = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${this.escapeOData(uploadedFileUrl)}')`), 'POST', JSON.stringify({}), { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
            if (!removed.ok && meta.confidential) this.setState({ error: `SECURITY CHECK: ${file.name} could not be secured and SharePoint also refused cleanup (${removed.status}). Ask a Kapture Super Admin to immediately inspect its permissions.` });
          } catch { if (meta.confidential) this.setState({ error: `SECURITY CHECK: ${file.name} could not be secured or automatically removed. Ask a Kapture Super Admin to immediately inspect its permissions.` }); }
        }
        failures.push(file);
        failureDetails.push(`${file.name}: ${uploadError instanceof Error ? uploadError.message : 'SharePoint upload or permission operation failed.'}`);
      }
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
    this.setState({ uploading: false, failedFiles: failures, selectedFiles: failures, selectedFile: failures[0], uploadDisplayTitle: failures.length === 1 ? this.state.uploadDisplayTitle : '', message: `${uploadedCount} of ${files.length} files uploaded successfully.${failures.length ? ` ${failures.length} failed; use Retry failed files after checking their metadata or permissions.` : ''}${indexWarning}`, error: failures.length ? `Some files could not be uploaded. ${failureDetails.join(' ')}` : '', uploadProgress: '' });
    await this.loadFiles();
  }
  private async upload(): Promise<void> { return this.uploadBatch(); }
  private openPreview = async (file: IKnowledgeFile): Promise<void> => {
    this.setState({ previewFile: file, previewUrl: '', previewLoading: true, previewError: '', readerPages: [], readerHtml: '' });
    const ext = (file.Name.split('.').pop() || '').toLowerCase();
    try {
      const videoTypes = ['mp4','m4v','mov','webm','ogv','avi','wmv','mkv','mpeg','mpg'];
      if (videoTypes.indexOf(ext) >= 0) {
        this.setState({ previewUrl: this.sharePointFileUrl(file.ServerRelativeUrl), previewLoading: false });
        return;
      }
      const escaped = file.ServerRelativeUrl.replace(/'/g, "''");
      const response = await this.request(this.api(`/web/GetFileByServerRelativeUrl('${escaped}')/$value`), 'GET');
      if (!response.ok) throw new Error(`Could not load this document (${response.status}). Check SharePoint permissions.`);
      const buffer = await response.arrayBuffer();
      const rendered = await renderKaptureKnowledge(file.Name, buffer);
      if (rendered.kind === 'unsupported') throw new Error(rendered.message || 'This format cannot be rendered in Kapture.');
      this.setState({ readerHtml: rendered.html, readerPages: [], previewUrl: '', previewLoading: false, previewError: rendered.message || '' });
    } catch (error) {
      this.setState({ previewLoading: false, previewError: error instanceof Error ? error.message : 'Unable to open this document.' });
    }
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
        <div className={styles.analyticsCard} style={{gridColumn:'1 / -1'}}><h3>Document confidentiality governance</h3><p>Control whether Department Admins can assign or update confidentiality for documents within their authorised department scope.</p><label className={styles.settingToggle}><input type="checkbox" checked={!!(this.state.config.departmentAdminConfidentialityManagement && this.state.config.departmentAdminConfidentialityManagement.enabled)} onChange={e=>update('departmentAdminConfidentialityManagement',{enabled:e.target.checked})}/> Allow Department Admins to manage confidentiality</label><small>OFF: only Super Admins can manage confidentiality. ON: Department Admins can manage it only for documents in their authorised departments. Turning this OFF does not alter existing document permissions or recipients. Super Admins always retain control.</small></div>
        <div className={styles.analyticsCard} style={{gridColumn:'1 / -1'}}><h3>Admin maintenance</h3><p>One-time maintenance tools for Kapture Super Admins. These actions are not part of routine repository management.</p><div style={{display:'flex',alignItems:'center',justifyContent:'space-between',gap:18,flexWrap:'wrap',padding:'14px 16px',border:'1px solid #e5e9ef',borderRadius:10,background:'#fbfcfe'}}><div style={{flex:'1 1 420px',minWidth:0}}><strong style={{display:'block',color:'#202938',marginBottom:4}}>Secure existing restricted metadata</strong><span style={{display:'block',fontSize:12,lineHeight:1.55,color:'#64748b'}}>Use this only when documents were already confidential before protected metadata was introduced in v0.6.3.0. It migrates eligible records from the shared index into permission-protected metadata files. If you have not previously made documents confidential, no migration is needed.</span></div><button className={styles.refresh} disabled={this.state.metadataSaving || this.state.loading} onClick={this.migrateRestrictedMetadata}>{this.state.metadataSaving ? 'Securing metadata…' : '🔒 Secure existing metadata'}</button></div></div>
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
          <label className={styles.settingToggle}><input type="checkbox" checked={this.state.config.showTopics} onChange={e => update('showTopics', e.target.checked)} /> Show curated knowledge collections</label>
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
          <button type="button" className={styles.sharePointImportButton} disabled={!this.state.canUpload} onClick={this.openSharePointImport}><span>▣</span><strong>Import directly from SharePoint</strong><small>Browse existing folders · Select files or entire folders · No downloading required</small><b>Browse SharePoint →</b></button>
          <div className={styles.formGrid}><label className={styles.field}>Department<select value={this.state.department} onChange={e => this.setState({ department: e.target.value, subDepartment: '' })}><option value="">Select department</option>{DEPARTMENTS.filter(d => this.state.isSuperAdmin || this.state.allowedDepartments.indexOf(d) >= 0).map(d => <option key={d} value={d}>{d}</option>)}</select></label>
            {this.state.department === 'Operations' && <label className={styles.field}>Operations sub-department<select value={this.state.subDepartment} onChange={e => this.setState({ subDepartment: e.target.value })}><option value="">Select sub-department</option>{OPERATIONS.map(d => <option key={d} value={d}>{d}</option>)}</select></label>}
            <label className={styles.field}>Document category<select value={this.state.category} onChange={e => this.setState({ category: e.target.value })}><option value="">Select category</option>{CATEGORIES.map(c => <option key={c} value={c}>{c}</option>)}</select></label>
            <label className={styles.field}>Confidentiality level<select value={this.state.uploadConfidentiality} onChange={e=>this.setState({uploadConfidentiality:e.target.value as any,selectedAccessPeople:[],accessEmailQuery:'',accessEmailSuggestions:[]})} disabled={!this.state.isSuperAdmin && !(this.state.config.departmentAdminConfidentialityManagement && this.state.config.departmentAdminConfidentialityManagement.enabled)}><option value="Company-wide">Company-wide</option><option value="Restricted">Restricted</option><option value="Leadership Only">Leadership Only</option></select></label>{this.state.uploadConfidentiality==='Restricted' && <div className={`${styles.field} ${styles.full} ${styles.peoplePickerField}`}><span>Authorised employees <small>Required for Restricted documents</small></span><div className={styles.peoplePickerBox}>{this.state.selectedAccessPeople.map(person=><span className={styles.peoplePickerChip} key={person.email}>{person.displayText} <small>{person.email}</small><button type="button" onClick={()=>this.removeAccessPerson(person.email)}>×</button></span>)}<input type="text" value={this.state.accessEmailQuery} onChange={e=>this.searchAccessPeople(e.target.value)} placeholder="Search employee name or email…" autoComplete="off"/></div>{this.state.accessEmailSuggestions.length>0 && <div className={styles.peoplePickerSuggestions}>{this.state.accessEmailSuggestions.map(person=><button type="button" key={person.key} onClick={()=>this.addAccessPerson(person)}><strong>{person.displayText}</strong><small>{person.email}</small></button>)}</div>}<small>Select one or more employees from the SharePoint directory. The selected audience receives document-level read access.</small></div>}<label className={styles.field}>Display title <input value={this.state.uploadDisplayTitle} onChange={e=>this.setState({uploadDisplayTitle:e.target.value})} placeholder={this.state.selectedFiles.length===1 ? this.state.selectedFiles[0].name : 'Optional; use CSV for individual titles'} disabled={this.state.selectedFiles.length>1 && !Object.keys(this.state.manifest).length}/></label><label className={styles.settingToggle}><input type="checkbox" checked={this.state.uploadMustRead} onChange={e=>this.setState({uploadMustRead:e.target.checked})}/> Mark as must-read {this.state.selectedFiles.length>1 && !Object.keys(this.state.manifest).length ? '(applies to all files)' : ''}</label>
            <label className={`${styles.field} ${styles.full}`}>Description <textarea rows={2} value={this.state.description} onChange={e => this.setState({ description: e.target.value })} placeholder="What is this resource about? (optional)" /></label>
            <div className={`${styles.field} ${styles.full}`}><span className={styles.fieldLabel}>Suggested tags <small>Select all that apply or add your own</small></span><div className={styles.tagPicker}>{[...TAG_OPTIONS, ...this.state.customTagOptions.filter(tag => TAG_OPTIONS.indexOf(tag) < 0)].map(tag => <button type="button" key={tag} className={`${styles.tagOption} ${this.state.tags.indexOf(tag) >= 0 ? styles.tagSelected : ''}`} onClick={() => this.toggleTag(tag)}>{this.state.tags.indexOf(tag) >= 0 ? '✓ ' : '+ '}{tag}</button>)}</div><div style={{display:'flex',gap:8,marginTop:9}}><input aria-label="Custom tag" value={this.state.customTagInput} onChange={e=>this.setState({customTagInput:e.target.value})} onKeyDown={e=>{if(e.key==='Enter'){e.preventDefault();this.addCustomTag();}}} placeholder="Add a custom tag…" style={{flex:1,minWidth:0,padding:'9px 11px',border:'1px solid #dbe1e8',borderRadius:8}}/><button type="button" className={styles.refresh} onClick={this.addCustomTag}>＋ Add tag</button></div>{this.state.tags.length>0&&<div style={{display:'flex',gap:6,flexWrap:'wrap',marginTop:8}}>{this.state.tags.map(tag=><button type="button" key={tag} className={`${styles.tagOption} ${styles.tagSelected}`} onClick={()=>this.toggleTag(tag)} title="Remove tag">{tag} ×</button>)}</div>}</div></div>
          <div style={{display:'flex',gap:10,flexWrap:'wrap',margin:'12px 0'}}><button type="button" className={styles.refresh} onClick={this.downloadManifestTemplate}>Download Excel manifest template</button><label className={styles.refresh} style={{cursor:'pointer'}}>Import completed manifest<input type="file" accept=".csv,.xlsx,.xls,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={this.onManifestChange} style={{display:'none'}} /></label></div><small style={{display:'block',color:'#64748b',marginBottom:10}}>{Object.keys(this.state.manifest).length ? `Manifest loaded: ${Object.keys(this.state.manifest).length} filename mappings. Filenames must match exactly.` : 'Use common metadata for the whole batch, or import an Excel/CSV manifest. Use ConfidentialityLevel (Company-wide, Restricted, Leadership Only) and AuthorizedEmails (semicolon-separated) per file. Restricted rows require at least one employee email.'}</small><button className={styles.primary} disabled={this.state.uploading || !this.state.canUpload} onClick={() => this.upload()}>{this.state.uploading ? <><span className={styles.spinner} /> Uploading batch…</> : this.state.failedFiles.length ? `Retry ${this.state.failedFiles.length} failed files →` : `Upload ${this.state.selectedFiles.length || ''} files to repository →`}</button>
          {this.state.uploadProgress && <div style={{marginTop:12,padding:12,background:'#f1f5f9',borderRadius:8,color:'#334155'}}>{this.state.uploadProgress}</div>}<div className={styles.secureNote}><span>▣</span> Files are stored in SharePoint folders. Access remains governed by your organisation's permissions.</div>
        </section>
        <section className={styles.libraryCard}><div className={styles.libraryHead}><div><span className={styles.kicker}>YOUR CONTENT</span><h3>Repository documents</h3><p>Files stored in the knowledge repository. Select Edit metadata to update an existing document without re-uploading it.</p></div><div style={{display:'flex',alignItems:'center',gap:10}}>{this.state.isSuperAdmin && <button className={styles.refresh} disabled={this.state.metadataSaving || this.state.loading} onClick={this.reindexMissingMetadata}>↻ Re-index missing metadata</button>}<div className={styles.count}>{this.scopedFiles.length}<small>FILES</small></div></div></div>
          <div className={styles.searchBox}><span>⌕</span><input value={this.state.search} onChange={e => this.setState({ search: e.target.value, page: 1 })} placeholder="Search documents by name…" /></div><div style={{display:'flex',gap:8,margin:'10px 0',flexWrap:'wrap'}}><select aria-label="Filter department" value={this.state.filterDepartment} onChange={e=>this.setState({filterDepartment:e.target.value,page:1})}><option value="">All departments</option>{DEPARTMENTS.map(d=><option key={d} value={d}>{d}</option>)}</select><select aria-label="Filter category" value={this.state.filterCategory} onChange={e=>this.setState({filterCategory:e.target.value,page:1})}><option value="">All categories</option>{CATEGORIES.map(c=><option key={c} value={c}>{c}</option>)}</select></div>
          {this.state.loading ? <div className={styles.empty}>Loading repository…</div> : this.visibleFiles.length === 0 ? <div className={styles.empty}><span>▤</span><strong>{this.scopedFiles.length ? 'No matching documents' : 'Your knowledge library is ready'}</strong><small>{this.scopedFiles.length ? 'Try another search term.' : 'Your uploaded resources will appear here.'}</small></div> : <div className={styles.fileList}>{this.visibleFiles.slice((this.state.page-1)*this.state.pageSize,this.state.page*this.state.pageSize).map(file => <div className={styles.file} key={file.ServerRelativeUrl}><button type="button" className={styles.fileCardButton} onClick={()=>this.openPreview(file)} aria-label={`Open ${file.Name}`}><div className={styles.fileIcon}>{file.Name.toLowerCase().match(/\.(mp4|mov|wmv|avi|m4v|webm)$/) ? '▶' : 'DOC'}</div><div className={styles.fileInfo}><strong>{file.DisplayTitle || file.Name}</strong><span>{file.Name} · Modified {this.formatDate(file.TimeLastModified)} · {Math.max(1, Math.round(Number(file.Length || 0) / 1024))} KB</span></div></button><button type="button" className={styles.refresh} onClick={()=>this.beginEditMetadata(file)}>Edit metadata</button>{(this.state.isSuperAdmin || (this.state.config.departmentAdminConfidentialityManagement && this.state.config.departmentAdminConfidentialityManagement.enabled && this.state.allowedDepartments.indexOf(file.Department || '') >= 0)) && <button type="button" className={styles.refresh} onClick={()=>this.openAccessManagement(file)}>Manage access</button>}</div>)}</div>}
          {this.visibleFiles.length > this.state.pageSize && <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'12px 0'}}><span style={{fontSize:12,color:'#64748b'}}>Showing {(this.state.page-1)*this.state.pageSize+1}–{Math.min(this.state.page*this.state.pageSize,this.visibleFiles.length)} of {this.visibleFiles.length}</span><div style={{display:'flex',gap:8}}><button className={styles.refresh} disabled={this.state.page===1} onClick={()=>this.setState({page:this.state.page-1})}>Previous</button><button className={styles.refresh} disabled={this.state.page*this.state.pageSize>=this.visibleFiles.length} onClick={()=>this.setState({page:this.state.page+1})}>Next</button></div></div>}<div className={styles.libraryFoot}><span className={styles.liveDot} /> Repository contents loaded</div>
        </section>
      </div>
      <section className={styles.analytics}><div className={styles.analyticsHeading}><div><span className={styles.kicker}>REPOSITORY INSIGHTS</span><h2>Knowledge coverage</h2><p>Live counts calculated from each document’s repository folder path.</p></div><div className={styles.totalMetric}><strong>{this.scopedFiles.length}</strong><span>TOTAL DOCUMENTS</span></div></div><div className={styles.analyticsGrid}><div className={styles.analyticsCard}><h3>Documents by department</h3><p>Where organisational knowledge is currently stored</p>{this.departmentStats.map(item => <div className={styles.statRow} key={item.name}><div><span>{item.name}</span><b>{item.count}</b></div><div className={styles.barTrack}><i style={{ width: `${(item.count / maxDept) * 100}%` }} /></div></div>)}</div><div className={styles.analyticsCard}><h3>Documents by category</h3><p>Content mix across the repository</p>{this.categoryStats.map(item => <div className={styles.statRow} key={item.name}><div><span>{item.name}</span><b>{item.count}</b></div><div className={styles.barTrack}><i style={{ width: `${(item.count / maxCat) * 100}%` }} /></div></div>)}</div><div className={styles.analyticsCard}><h3>Operations capabilities</h3><p>Knowledge coverage across Operations sub-departments</p>{this.operationsStats.map(item => <div className={styles.statRow} key={item.name}><div><span>{item.name}</span><b>{item.count}</b></div><div className={styles.barTrack}><i style={{ width: `${(item.count / maxOps) * 100}%` }} /></div></div>)}</div></div><div className={styles.analyticsNote}>Department, sub-department and category counts are inferred from folder locations. Descriptions and selected tags are stored in a small application index file in the repository root.</div></section>
      </>}
      {this.state.sharePointImportOpen && <div className={styles.metadataModal} role="dialog" aria-modal="true" aria-label="Import documents from SharePoint"><section className={`${styles.metadataDialog} ${styles.sharePointImportDialog}`}><div className={styles.sharePointImportHeader}><div><span className={styles.kicker}>DIRECT SHAREPOINT IMPORT</span><h2 style={{margin:'6px 0'}}>Browse SharePoint documents</h2><p style={{margin:0,color:'#64748b'}}>Select existing files or import an entire folder. Files are copied server-to-server; nothing is downloaded to your computer.</p></div><button className={styles.refresh} disabled={this.state.sourceImporting} onClick={()=>this.setState({sharePointImportOpen:false})}>Close ✕</button></div>{this.state.error && <div className={styles.error} style={{marginTop:12}}>{this.state.error}</div>}<div className={styles.secureNote} style={{marginTop:12}}><span>▣</span> Copied files initially inherit destination-folder permissions; source item-level permissions are not copied. The Excel manifest applies confidentiality per document. Restricted rows require authorised employee emails, and the importer validates the whole batch before copying.</div>
        <div className={styles.analyticsCard} style={{marginTop:14,display:'grid',gap:8}}><strong>1. Upload Excel metadata manifest (recommended for bulk imports)</strong><div style={{display:'flex',gap:10,flexWrap:'wrap',alignItems:'center'}}><label className={styles.refresh} style={{cursor:'pointer'}}>Choose Excel / CSV manifest<input type="file" accept=".xlsx,.xls,.csv,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={this.onManifestChange} style={{display:'none'}} /></label><button type="button" className={styles.refresh} onClick={this.downloadManifestTemplate}>Download Excel template</button><span style={{color:'#64748b',fontSize:12}}>{Object.keys(this.state.manifest).length ? `${Object.keys(this.state.manifest).length} metadata row(s) loaded` : 'Without a manifest, the common metadata settings below will be used.'}</span></div><small style={{color:'#64748b'}}>Required columns: FileName, Department, Category. Optional: SourcePath, DisplayTitle, SubDepartment, Description, Tags, MustRead, ConfidentialityLevel, AuthorizedEmails. Use SourcePath to distinguish same-named files in different folders.</small></div>
        {!Object.keys(this.state.manifest).length && this.state.uploadConfidentiality !== 'Company-wide' && <div className={styles.error} style={{marginTop:10}}><strong>Batch-wide confidentiality warning:</strong> No Excel manifest is loaded. Every selected file will receive the same {this.state.uploadConfidentiality} setting and the same authorised audience. For mixed Mechanical content, load the Excel manifest so only Work Order Forms are Restricted and ordinary training/reference documents remain Company-wide.</div>}
        <div className={styles.sourceBrowserToolbar}><label className={styles.field}>Document library<select value={this.state.sourceLibraryRoot} disabled={this.state.sourceImporting} onChange={e=>{this.setState({sourceLibraryRoot:e.target.value,sourceSelectedFiles:[]});this.browseSourceFolder(e.target.value);}}>{this.state.sourceLibraries.map(lib=><option key={lib.ServerRelativeUrl} value={lib.ServerRelativeUrl}>{lib.Title}</option>)}</select></label><div className={styles.sourcePath}><small>Current folder</small><strong>{this.state.sourceCurrentPath || 'Loading…'}</strong></div></div>
        <div className={styles.sourceBrowserActions}><button type="button" className={styles.refresh} disabled={this.state.sourceLoading || this.state.sourceImporting || !this.state.sourceCurrentPath || this.state.sourceCurrentPath===this.state.sourceLibraryRoot} onClick={()=>{const parent=this.state.sourceCurrentPath.substring(0,this.state.sourceCurrentPath.lastIndexOf('/'));this.browseSourceFolder(parent.length>=this.state.sourceLibraryRoot.length?parent:this.state.sourceLibraryRoot);}}>← Parent folder</button><button type="button" className={styles.refresh} disabled={this.state.sourceLoading || this.state.sourceImporting || !this.state.sourceCurrentPath} onClick={this.selectAllSourceFolderFiles}>Select all files in this folder + subfolders</button></div>
        <div className={styles.sourceBrowserList}>{this.state.sourceLoading ? <div className={styles.empty}>Loading SharePoint contents…</div> : <>{this.state.sourceFolders.map(folder=><button type="button" className={styles.sourceBrowserRow} key={folder.ServerRelativeUrl} onClick={()=>this.browseSourceFolder(folder.ServerRelativeUrl)}><span>📁</span><strong>{folder.Name}</strong><small>Open folder →</small></button>)}{this.state.sourceFiles.map(file=>{const selected=this.state.sourceSelectedFiles.some(f=>f.ServerRelativeUrl===file.ServerRelativeUrl);return <label className={styles.sourceBrowserRow} key={file.ServerRelativeUrl}><input type="checkbox" checked={selected} onChange={()=>this.toggleSourceFile(file)}/><span>📄</span><strong>{file.Name}</strong><small>{file.Length ? `${Math.max(1,Math.round(Number(file.Length)/1024))} KB` : 'Select file'}</small></label>;})}{!this.state.sourceFolders.length&&!this.state.sourceFiles.length&&<div className={styles.empty}>This folder contains no documents or subfolders.</div>}</>}</div>
        <div className={styles.sourceImportFooter}><div><strong>{this.state.sourceSelectedFiles.length} selected</strong><small>Destination: {Object.keys(this.state.manifest).length ? 'Per-file Excel metadata' : `${this.state.department || 'Choose department'} / ${this.state.category || 'Choose category'}`}</small>{this.state.sourceImportProgress&&<small>{this.state.sourceImportProgress}</small>}</div><button type="button" className={styles.primary} disabled={this.state.sourceImporting||!this.state.sourceSelectedFiles.length} onClick={this.importSelectedFromSharePoint}>{this.state.sourceImporting?<><span className={styles.spinner}/> Importing…</>:`Import ${this.state.sourceSelectedFiles.length} selected →`}</button></div>
      </section></div>}
      {this.state.accessFile && <div className={styles.metadataModal} role="dialog" aria-modal="true" aria-label="Manage document confidentiality"><section className={styles.metadataDialog}><div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:12}}><div><span className={styles.kicker}>DOCUMENT CONFIDENTIALITY</span><h2 style={{margin:'6px 0'}}>Manage document access</h2><p style={{margin:0,color:'#64748b'}}>{this.state.accessFile.Name}</p></div><button className={styles.refresh} disabled={this.state.accessSaving} onClick={()=>this.setState({accessFile:undefined})}>Close ✕</button></div><div className={styles.metadataFormScroll}><div className={styles.analyticsCard} style={{marginTop:18}}><p>SharePoint permissions are applied to the document itself. These permissions also govern direct SharePoint links.</p><label className={styles.field}>Confidentiality level<select value={this.state.accessLevel} onChange={e=>this.setState({accessLevel:e.target.value as any})}><option value="Company-wide">Company-wide</option><option value="Restricted">Restricted</option><option value="Leadership Only">Leadership Only</option></select></label>{this.state.accessLevel!=='Company-wide' && <><div className={styles.field + ' ' + styles.peoplePickerField}><span>Authorised employees</span><div className={styles.peoplePickerBox}>{this.state.selectedAccessPeople.map(person=><span className={styles.peoplePickerChip} key={person.email}>{person.displayText} <small>{person.email}</small><button type="button" aria-label={'Remove ' + person.email} onClick={()=>this.removeAccessPerson(person.email)}>×</button></span>)}<input type="text" value={this.state.accessEmailQuery} onChange={e=>this.searchAccessPeople(e.target.value)} onKeyDown={e=>{if(e.key==='Enter' && this.state.accessEmailSuggestions.length){e.preventDefault();this.addAccessPerson(this.state.accessEmailSuggestions[0]);}}} placeholder="Start typing a name or email address…" autoComplete="off"/></div>{this.state.accessEmailSearchLoading && <small>Searching your organisation directory…</small>}{this.state.accessEmailSuggestions.length>0 && <div className={styles.peoplePickerSuggestions} role="listbox">{this.state.accessEmailSuggestions.map(person=><button type="button" role="option" key={person.key} onClick={()=>this.addAccessPerson(person)}><strong>{person.displayText}</strong><small>{person.email}</small></button>)}</div>}{!this.state.accessEmailSearchLoading && this.state.accessEmailSearchError && <small style={{color:'#b42318'}}>{this.state.accessEmailSearchError}</small>}{!this.state.accessEmailSearchLoading && !this.state.accessEmailSearchError && this.state.accessEmailQuery.trim().length>=2 && this.state.accessEmailSuggestions.length===0 && <small>No directory matches returned. Try the employee's name or a shorter part of the email address. If the employee still cannot be found, use manual entry.</small>}<small>Select employees from the SharePoint directory. Restricted access requires at least one selected employee.</small><details className={styles.manualEmailEntry}><summary>Enter email address manually</summary><textarea rows={2} value={this.state.accessEmails} onChange={e=>this.setState({accessEmails:e.target.value})} placeholder="employee@indovance.com, another@indovance.com"/><small>Use this only when directory search does not return the employee.</small></details></div><p style={{fontSize:12,color:'#64748b'}}>{this.state.accessLevel==='Leadership Only'?'Leadership Only uses the Kapture Leadership SharePoint group. ':''}Kapture Super Admins retain full control. Selected employees receive read access. Department Admins are not automatically granted access merely because they administer a department.</p></>}</div></div><div className={styles.settingsActions}><button className={styles.primary} disabled={this.state.accessSaving} onClick={this.applyDocumentAccess}>{this.state.accessSaving?'Applying SharePoint permissions…':'Apply confidentiality settings'}</button><small>Company-wide restores inherited folder permissions. Restricted and Leadership Only break inheritance on this document and grant access only to the selected audience and Kapture Super Admins. Restricted access is granted to the selected employee accounts; Leadership Only uses the Kapture Leadership group.</small></div></section></div>}
      {this.state.editingFile && <div className={styles.metadataModal} role="dialog" aria-modal="true" aria-label="Edit document metadata"><section className={styles.metadataDialog}><div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:12}}><div><span className={styles.kicker}>REPOSITORY METADATA</span><h2 style={{margin:'6px 0'}}>Edit document details</h2><p style={{margin:0,color:'#64748b'}}>{this.state.editingFile.Name}</p></div><button className={styles.refresh} onClick={()=>this.setState({editingFile:undefined})}>Close ✕</button></div><div className={styles.metadataFormScroll}><div className={styles.settingsGrid} style={{marginTop:18}}><label className={styles.field}>Display title<input value={this.state.editTitle} onChange={e=>this.setState({editTitle:e.target.value})}/></label><label className={styles.field}>Department<select value={this.state.editDepartment} onChange={e=>this.setState({editDepartment:e.target.value,editSubDepartment:''})}><option value="">Select department</option>{DEPARTMENTS.filter(d=>this.state.isSuperAdmin||this.state.allowedDepartments.indexOf(d)>=0).map(d=><option key={d} value={d}>{d}</option>)}</select></label>{this.state.editDepartment==='Operations'&&<label className={styles.field}>Operations sub-department<select value={this.state.editSubDepartment} onChange={e=>this.setState({editSubDepartment:e.target.value})}><option value="">Select sub-department</option>{OPERATIONS.map(d=><option key={d} value={d}>{d}</option>)}</select></label>}<label className={styles.field}>Category<select value={this.state.editCategory} onChange={e=>this.setState({editCategory:e.target.value})}><option value="">Select category</option>{CATEGORIES.map(c=><option key={c} value={c}>{c}</option>)}</select></label><label className={`${styles.field} ${styles.full}`}>Description<textarea rows={3} value={this.state.editDescription} onChange={e=>this.setState({editDescription:e.target.value})}/></label><div className={`${styles.field} ${styles.full}`}><span className={styles.fieldLabel}>Tags <small>Select predefined tags or add your own</small></span><div className={styles.tagPicker}>{[...TAG_OPTIONS, ...this.state.customTagOptions.filter(tag => TAG_OPTIONS.indexOf(tag) < 0)].map(tag=>{const selected=this.state.editTags.split(/[;,]/).some(t=>t.trim().toLowerCase()===tag.toLowerCase());return <button type="button" key={tag} className={`${styles.tagOption} ${selected?styles.tagSelected:''}`} onClick={()=>this.toggleEditTag(tag)}>{selected?'✓ ':'＋ '}{tag}</button>;})}</div><div style={{display:'flex',gap:8,marginTop:9}}><input aria-label="Add custom metadata tag" value={this.state.customTagInput} onChange={e=>this.setState({customTagInput:e.target.value})} onKeyDown={e=>{if(e.key==='Enter'){e.preventDefault();this.addEditCustomTag();}}} placeholder="Add a custom tag…" style={{flex:1,minWidth:0,padding:'9px 11px',border:'1px solid #dbe1e8',borderRadius:8}}/><button type="button" className={styles.refresh} onClick={this.addEditCustomTag}>＋ Add tag</button></div><small>Selected: {this.state.editTags || 'No tags selected'}</small></div><label className={styles.settingToggle}><input type="checkbox" checked={this.state.editMustRead} onChange={e=>this.setState({editMustRead:e.target.checked})}/> Mark as must-read</label></div></div><div className={styles.settingsActions}><button className={styles.primary} disabled={this.state.metadataSaving} onClick={this.saveMetadata}>{this.state.metadataSaving?'Saving…':'Save metadata'}</button><small>General metadata is saved in _KaptureIndex.json; confidential metadata stays in a permission-protected sidecar. If department, sub-department or category changes, the SharePoint file is moved into the matching repository folder.</small></div></section></div>}
      {this.state.previewFile && <div className={styles.readerShell}><header className={styles.readerHeader}><button className={styles.refresh} onClick={this.closeReader}>← Back to repository</button><div><strong>{this.state.previewFile.Name}</strong><small>INDOVANCE KNOWLEDGE HUB · DOCUMENT READER</small></div><button className={styles.refresh} onClick={this.closeReader}>Close ✕</button></header><main className={styles.readerContent}>{this.state.previewLoading ? <div className={styles.empty}>Preparing your document…</div> : this.state.previewError ? <div className={styles.error}>{this.state.previewError}</div> : this.state.readerHtml ? <article className={styles.readerArticle} dangerouslySetInnerHTML={{ __html: this.state.readerHtml }} /> : this.state.readerPages.length ? <div className={styles.readerPdf}>{this.state.readerPages.map((src,index)=><section key={index}><span>PAGE {index+1} OF {this.state.readerPages.length}</span><img src={src} alt={`Original PDF page ${index+1}`} /></section>)}</div> : this.state.previewUrl ? (['mp4','m4v','mov','webm','ogv','avi','wmv','mkv','mpeg','mpg'].indexOf(((this.state.previewFile && this.state.previewFile.Name) || '').split('.').pop()!.toLowerCase()) >= 0 ? <div className={styles.readerVideo}><video controls playsInline preload="metadata" src={this.state.previewUrl}>Your browser cannot play this video format.</video><p>Playback is streamed from SharePoint. If your browser does not support this codec, use the original file in SharePoint.</p></div> : <a href={this.state.previewUrl} target="_blank" rel="noopener noreferrer">Open original file</a>) : null}</main></div>}<footer className={styles.footer}><span>INDOVANCE <b>·</b> KNOWLEDGE OPERATIONS</span><span>Built for sharing what we know.</span></footer>
    </div>;
  }
}
