/*
 * SmartForm – SPFx 1.4.1 host web part (SharePoint Server Subscription Edition / 2019).
 *
 * SP SE pins SPFx to 1.4.1/1.5.1 (TypeScript 2.4, React 15, webpack 3), while KendoReact
 * needs React >= 18 and a modern TypeScript. So the engine (designer + runtime) is a
 * separate, self-contained bundle (smartform.js / .css, built with Vite) and this
 * web part only loads it with SPComponentLoader and calls window.SmartForm.
 * Keep this file TypeScript 2.4 compatible: no ?. / ?? / unknown.
 */
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart,
  IPropertyPaneConfiguration,
  IPropertyPaneDropdownOption,
  PropertyPaneDropdown,
  PropertyPaneTextField,
  PropertyPaneChoiceGroup,
  PropertyPaneSlider
} from '@microsoft/sp-webpart-base';
import { SPComponentLoader } from '@microsoft/sp-loader';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import * as strings from 'SmartFormWebPartStrings';

export interface ISmartFormWebPartProps {
  view: string;          // "form" | "designer"
  listId: string;        // list guid or "" = take ?List= / ?list= from the url
  formMode: string;      // "auto" | "new" | "edit" | "display"
  itemId: string;
  storage: string;       // "ashx" | "library"
  assetsUrl: string;     // folder of smartform.js/css ("" = same folder as this web part)
  height: number;        // designer height (px)
}

interface ISmartFormApi {
  mountDesigner(el: Element, o: any): void;
  mountForm(el: Element, o: any): void;
  unmount(el: Element): void;
  version: string;
}

export default class SmartFormWebPart extends BaseClientSideWebPart<ISmartFormWebPartProps> {
  private _engine: Promise<ISmartFormApi>;
  private _lists: IPropertyPaneDropdownOption[] = [];
  private _host: HTMLElement;

  public render(): void {
    if (!this._host) {
      this.domElement.innerHTML = '<div class="smartform-spfx-host"></div>';
      this._host = this.domElement.firstChild as HTMLElement;
    }
    const listId = this._resolveListId();
    // designer without a list = "Form del sito" page (choose any list of the site)
    if (!listId && this.properties.view !== 'designer') {
      this._message(this.displayMode === DisplayMode.Edit ? strings.SelectListHint : strings.NoListConfigured);
      return;
    }

    this._loadEngine().then((api: ISmartFormApi) => {
      api.unmount(this._host);
      this._host.innerHTML = '';
      const ctx: any = this.context.pageContext;
      const base = {
        webUrl: ctx.web.serverRelativeUrl,
        listId: listId,
        storage: this.properties.storage || 'library',
        culture: ctx.cultureInfo && ctx.cultureInfo.currentUICultureName,
        engineUrl: this._assetsBase()   // used by "library" storage to generate the classic list-form pages
      };
      if (this.properties.view === 'designer') {
        this._host.style.height = (this.properties.height || 820) + 'px';
        api.mountDesigner(this._host, base);
      } else {
        this._host.style.height = '';
        const q = this._query();
        const mode = this.properties.formMode && this.properties.formMode !== 'auto'
          ? this.properties.formMode
          : (q.mode || (q.id ? 'edit' : 'new'));
        const itemId = parseInt(this.properties.itemId || q.id || '0', 10) || 0;
        api.mountForm(this._host, {
          webUrl: base.webUrl, listId: base.listId, storage: base.storage, culture: base.culture, engineUrl: base.engineUrl,
          mode: mode, itemId: itemId,
          onClose: (r: { saved: boolean; itemId?: number }) => this._afterClose(r)
        });
      }
    }).catch((e: Error) => this._message(strings.LoadError + ' ' + (e && e.message ? e.message : e)));
  }

  protected onDispose(): void {
    if (this._engine && this._host) {
      this._engine.then((api: ISmartFormApi) => api.unmount(this._host));
    }
    super.onDispose();
  }

  protected get dataVersion(): Version {
    return Version.parse('2.0');
  }

  protected get disableReactivePropertyChanges(): boolean {
    return true; // re-render only on "Apply" (avoids re-mounting the designer on every keystroke)
  }

  /* ------------------------------------------------------------------ engine */

  private _loadEngine(): Promise<ISmartFormApi> {
    if (!this._engine) {
      const base = this._assetsBase();
      SPComponentLoader.loadCss(base + 'smartform.css');
      this._engine = SPComponentLoader.loadScript(base + 'smartform.js', { globalExportsName: 'SmartForm' })
        .then(() => {
          const api: ISmartFormApi = (window as any).SmartForm;
          if (!api || !api.mountForm) { throw new Error('window.SmartForm non trovato in ' + base); }
          return api;
        });
    }
    return this._engine;
  }

  /** Default: the cdnBasePath this web part was loaded from. */
  private _assetsBase(): string {
    let b = (this.properties.assetsUrl || '').trim();
    if (!b) {
      const cfg: any = (this.manifest as any).loaderConfig;
      b = cfg && cfg.internalModuleBaseUrls && cfg.internalModuleBaseUrls[0] ? cfg.internalModuleBaseUrls[0] : '';
    }
    return b && b.charAt(b.length - 1) !== '/' ? b + '/' : b;
  }

  /* ------------------------------------------------------------------ helpers */

  private _query(): { [k: string]: string } {
    const out: { [k: string]: string } = {};
    const s = window.location.search.replace(/^\?/, '');
    if (!s) { return out; }
    s.split('&').forEach((p: string) => {
      const i = p.indexOf('=');
      const k = decodeURIComponent(i < 0 ? p : p.substring(0, i)).toLowerCase();
      out[k] = i < 0 ? '' : decodeURIComponent(p.substring(i + 1).replace(/\+/g, ' '));
    });
    return out;
  }

  private _resolveListId(): string {
    if (this.properties.listId) { return this.properties.listId; }
    const q = this._query();
    return q.list || q.listid || '';
  }

  private _afterClose(r: { saved: boolean; itemId?: number }): void {
    const src = this._sourceUrl(this._query().source);
    if (src) { window.location.href = src; return; }
    if (this.properties.formMode === 'new' && r.saved) { this.render(); return; } // ready for the next item
    if (window.history.length > 1) { window.history.back(); }
  }

  /** ?Source= from list buttons is often encoded twice (https%253A...): decode and keep same-origin only. */
  private _sourceUrl(raw: string): string {
    if (!raw) { return ''; }
    let v = raw;
    for (let i = 0; i < 3 && /%[0-9a-f]{2}/i.test(v); i++) {
      try { v = decodeURIComponent(v); } catch (e) { break; }
    }
    const origin = window.location.protocol + '//' + window.location.host;
    if (v.indexOf(origin + '/') === 0) { v = v.substring(origin.length); }
    return v.charAt(0) === '/' && v.charAt(1) !== '/' ? v : '';
  }

  private _message(text: string): void {
    if (!this._host) { return; }
    this._host.style.height = '';
    const div = document.createElement('div');
    div.style.cssText = 'padding:16px;border:1px dashed #c8c6c4;color:#605e5c;font-family:"Segoe UI",sans-serif';
    div.textContent = text;
    this._host.innerHTML = '';
    this._host.appendChild(div);
  }

  /* ------------------------------------------------------------------ property pane */

  protected onPropertyPaneConfigurationStart(): void {
    if (this._lists.length) { return; }
    const url = this.context.pageContext.web.absoluteUrl +
      "/_api/web/lists?$select=Id,Title&$filter=Hidden eq false and BaseTemplate eq 100&$orderby=Title";
    this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => r.json())
      .then((j: any) => {
        const rows: any[] = j.value || (j.d && j.d.results) || [];
        this._lists = [{ key: '', text: strings.FromUrl }].concat(rows.map((l: any) => ({ key: '{' + l.Id + '}', text: l.Title })));
        this.context.propertyPane.refresh();
      })
      .catch(() => { this._lists = [{ key: '', text: strings.FromUrl }]; });
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const isDesigner = this.properties.view === 'designer';
    const fields: any[] = [
      PropertyPaneChoiceGroup('view', {
        label: strings.ViewLabel,
        options: [{ key: 'form', text: strings.ViewForm }, { key: 'designer', text: strings.ViewDesigner }]
      }),
      PropertyPaneDropdown('listId', {
        label: strings.ListLabel,
        options: this._lists.length ? this._lists : [{ key: this.properties.listId || '', text: this.properties.listId || strings.Loading }]
      })
    ];
    if (isDesigner) {
      fields.push(PropertyPaneSlider('height', { label: strings.HeightLabel, min: 500, max: 1400, step: 20 }));
    } else {
      fields.push(PropertyPaneDropdown('formMode', {
        label: strings.ModeLabel,
        options: [
          { key: 'auto', text: strings.ModeAuto }, { key: 'new', text: strings.ModeNew },
          { key: 'edit', text: strings.ModeEdit }, { key: 'display', text: strings.ModeDisplay }
        ]
      }));
      fields.push(PropertyPaneTextField('itemId', { label: strings.ItemLabel, description: strings.ItemHint }));
    }
    // storage is essential (it decides where designs are saved): keep it in the first, always-open group
    fields.push(PropertyPaneChoiceGroup('storage', {
      label: strings.StorageLabel,
      options: [{ key: 'library', text: strings.StorageLibrary }, { key: 'ashx', text: strings.StorageAshx }]
    }));
    return {
      pages: [{
        header: { description: strings.Description },
        groups: [
          { groupName: strings.GroupGeneral, groupFields: fields },
          {
            groupName: strings.GroupAdvanced, groupFields: [
              PropertyPaneTextField('assetsUrl', { label: strings.AssetsLabel, description: strings.AssetsHint })
            ]
          }
        ]
      }]
    };
  }
}
