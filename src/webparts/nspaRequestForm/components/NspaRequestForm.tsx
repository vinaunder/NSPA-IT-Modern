import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { TextField } from 'office-ui-fabric-react/lib/TextField';
import { Dropdown, IDropdownOption } from 'office-ui-fabric-react/lib/Dropdown';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { PeoplePicker } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import { TaxonomyPicker, IPickerTerms } from '@pnp/spfx-controls-react/lib/TaxonomyPicker';
import { SiteBreadcrumb } from '@pnp/spfx-controls-react/lib/SiteBreadcrumb';
import * as strings from 'NspaRequestFormWebPartStrings';

import styles from './NspaRequestForm.module.scss';
import { ListRepository } from '../../../common/ListRepository';
import { ISupplierRequest, toSupplierRequestItem } from '../../../models/supplierRequests/SupplierRequest';
import { ActionButton } from '../../../components/ActionButton/ActionButton';

export interface INspaRequestFormProps {
  context: WebPartContext;
  title: string;
  /** Target list (model: src/models/supplierRequests). In mock mode nothing is written. */
  repository: ListRepository<ISupplierRequest>;
  /** Term set name or ID; when empty, `categories` is used instead. */
  termSet: string;
  categories: string[];
  showBreadcrumb: boolean;
}

export interface IReviewer {
  id: number;
  name: string;
  email: string;
  photoUrl: string;
  jobTitle?: string;
  department?: string;
}

export interface INspaRequestFormState {
  requestTitle: string;
  category: string;
  reviewer?: IReviewer;
  submitted: boolean;
  saving: boolean;
  message?: { type: MessageBarType; text: string };
  /** Remounts the people/taxonomy pickers to clear them after saving. */
  formKey: number;
}

/**
 * Figma: NSPA / SPFx / DynamicForm (9:1226) — SiteBreadcrumb, required fields,
 * PeoplePicker and a LivePersona-style reviewer card. PnP DynamicForm/LivePersona
 * are not available for SPFx 1.4.1, so this is a composed form that writes to a
 * SharePoint list through REST. List permissions still apply.
 */
export default class NspaRequestForm extends React.Component<INspaRequestFormProps, INspaRequestFormState> {
  constructor(props: INspaRequestFormProps) {
    super(props);
    this.state = { requestTitle: '', category: '', submitted: false, saving: false, formKey: 0 };
  }

  public render(): React.ReactElement<INspaRequestFormProps> {
    const s: INspaRequestFormState = this.state;
    const titleError: string = s.submitted && !s.requestTitle.trim() ? strings.Required : '';
    const categoryError: string = s.submitted && !s.category ? strings.Required : '';
    return (
      <section className={styles.nspaRequestForm}>
        <form className={styles.card} noValidate={true} onSubmit={(e: React.FormEvent<HTMLFormElement>) => this._submit(e)}>
          {this.props.showBreadcrumb && <div className={styles.breadcrumb}><SiteBreadcrumb context={this.props.context} /></div>}
          <h2 className={styles.title}>{this.props.title}</h2>
          {this.props.repository.isMock && <MessageBar messageBarType={MessageBarType.info}>{strings.PreviewMode}</MessageBar>}

          <div className={styles.row}>
            <div className={styles.field}>
              <TextField label={strings.RequestTitle} required={true} value={s.requestTitle}
                errorMessage={titleError} onChanged={(v: string) => this.setState({ requestTitle: v })} />
            </div>
            <div className={styles.field} key={`tax-${s.formKey}`}>
              {this.props.termSet
                ? <TaxonomyPicker label={`${strings.Taxonomy} *`} panelTitle={strings.Taxonomy} context={this.props.context}
                    termsetNameOrID={this.props.termSet} allowMultipleSelections={false} isTermSetSelectable={false}
                    onChange={(terms: IPickerTerms) => this.setState({ category: terms && terms.length ? terms[0].name : '' })} />
                : <Dropdown label={strings.Taxonomy} required={true} placeHolder={strings.SelectCategory}
                    options={this.props.categories.map((c: string): IDropdownOption => ({ key: c, text: c }))}
                    selectedKey={s.category || undefined} errorMessage={categoryError}
                    onChanged={(o: IDropdownOption) => this.setState({ category: String(o.key) })} />}
              {this.props.termSet && categoryError && <p className={styles.error} role='alert'>{categoryError}</p>}
            </div>
          </div>

          <div className={styles.people} key={`pp-${s.formKey}`}>
            <PeoplePicker context={this.props.context} titleText={strings.AssignedReviewer} personSelectionLimit={1}
              showtooltip={false} isRequired={false} selectedItems={(items: any[]) => this._onReviewer(items)} />
          </div>

          {s.reviewer && this._renderPersona(s.reviewer)}

          {s.message && <MessageBar messageBarType={s.message.type}>{s.message.text}</MessageBar>}

          <div className={styles.actions}>
            <ActionButton size='small' type='submit' disabled={s.saving}>{strings.SaveRequest}</ActionButton>
            {s.saving && <Spinner size={SpinnerSize.small} />}
          </div>
        </form>
      </section>
    );
  }

  /** LivePersona-style card (Figma 9:1242). */
  private _renderPersona(r: IReviewer): JSX.Element {
    const details: string = [r.jobTitle, r.department].filter((x: string) => !!x).join(' · ') || r.email;
    return (
      <div className={styles.persona}>
        <img className={styles.photo} src={r.photoUrl} width={32} height={32} alt='' role='presentation' />
        <div className={styles.personaText}>
          <span className={styles.personaName}>{r.name}</span>
          <span className={styles.personaDetails}>{details}</span>
        </div>
      </div>
    );
  }

  private _onReviewer(items: any[]): void {
    const item: any = items && items[0];
    if (!item) { this.setState({ reviewer: undefined }); return; }
    const reviewer: IReviewer = {
      id: parseInt(item.id, 10),
      name: item.primaryText || item.text,
      email: item.secondaryText,
      photoUrl: item.imageUrl
    };
    this.setState({ reviewer });
    this._loadProfile(reviewer);
  }

  /** Job title / department from the on-premises User Profile Service, when available. */
  private _loadProfile(reviewer: IReviewer): void {
    if (!reviewer.id) { return; }
    const webUrl: string = this.props.context.pageContext.web.absoluteUrl;
    const client: SPHttpClient = this.props.context.spHttpClient;
    const headers: { [key: string]: string } = { 'Accept': 'application/json;odata=nometadata', 'odata-version': '3.0' };
    // Resolve the claims login (e.g. i:0#.w|DOMAIN\user) of the site user, then read the profile
    client.get(`${webUrl}/_api/web/getuserbyid(${reviewer.id})?$select=LoginName`, SPHttpClient.configurations.v1, { headers })
      .then((res: SPHttpClientResponse) => res.ok ? res.json() : undefined)
      .then((user: any) => user && user.LoginName
        ? client.get(`${webUrl}/_api/SP.UserProfiles.PeopleManager/GetPropertiesFor(accountName=@v)?@v='${encodeURIComponent(user.LoginName)}'`,
            SPHttpClient.configurations.v1, { headers }).then((res: SPHttpClientResponse) => res.ok ? res.json() : undefined)
        : undefined)
      .then((json: any) => {
        if (!json || !this.state.reviewer || this.state.reviewer.id !== reviewer.id) { return; }
        const props: { [key: string]: string } = {};
        (json.UserProfileProperties || []).forEach((p: any) => { props[p.Key] = p.Value; });
        this.setState({ reviewer: { ...reviewer, jobTitle: json.Title || props.Title, department: props.Department } });
      })
      .catch(() => { /* profile service unavailable: keep the e-mail as details */ });
  }

  private _submit(e: React.FormEvent<HTMLFormElement>): void {
    e.preventDefault();
    this.setState({ submitted: true, message: undefined });
    if (!this.state.requestTitle.trim() || !this.state.category) {
      this.setState({ message: { type: MessageBarType.error, text: strings.FixErrors } });
      return;
    }
    const request: ISupplierRequest = {
      title: this.state.requestTitle.trim(),
      category: this.state.category,
      reviewerId: this.state.reviewer ? this.state.reviewer.id : undefined
    };
    const savedText: string = this.props.repository.isMock ? strings.SavedMock : strings.Saved;
    this.setState({ saving: true });
    this.props.repository.addItem(toSupplierRequestItem(request))
      .then(() => this.setState({
        saving: false, submitted: false, requestTitle: '', category: '', reviewer: undefined, formKey: this.state.formKey + 1,
        message: { type: MessageBarType.success, text: savedText }
      }))
      .catch((err: Error) => this.setState({ saving: false, message: { type: MessageBarType.error, text: `${strings.SaveError} ${err.message}` } }));
  }
}
