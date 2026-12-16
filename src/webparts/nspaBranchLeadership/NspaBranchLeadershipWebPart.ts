import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode, Environment, EnvironmentType } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart, IPropertyPaneConfiguration, IPropertyPaneField, PropertyPaneTextField, PropertyPaneFieldType
} from '@microsoft/sp-webpart-base';
import {
  PropertyFieldPeoplePicker, PrincipalType, IPropertyFieldGroupOrPerson
} from '@pnp/spfx-property-controls/lib/PropertyFieldPeoplePicker';
import * as strings from 'NspaBranchLeadershipWebPartStrings';

import NspaBranchLeadership, { INspaBranchLeadershipProps, IBranchLeader } from './components/NspaBranchLeadership';
import { LeaderPhotos, ILeaderPhotosProps, ILeaderPhotoPerson } from './components/LeaderPhotos';
import { SpRestService, IUserProfileInfo } from '../../common/SpRestService';
import { prepareImage, IPreparedImage } from '../../common/image';
import { branchLeadersMock } from '../../mocks/branchLeaders.mock';

export interface INspaBranchLeadershipWebPartProps {
  title: string;
  /** People picked in the property pane (PnP PropertyFieldPeoplePicker). */
  leaders: IPropertyFieldGroupOrPerson[];
  /** Replaces the job title of the user profile, one line per person (optional). */
  roles: string;
  /** Photos uploaded in the property pane (Site Assets URL by login); they replace the profile picture. */
  photos: { [login: string]: string };
}

/**
 * Branch leadership: the people the editor picks, with name, job title and photo from the
 * User Profile service. If the profile cannot be read, the picker data and the farm's
 * userphoto.aspx are used. A photo uploaded in the property pane (saved in Site Assets) replaces the
 * profile picture. In the local workbench the Figma leader is shown.
 */
export default class NspaBranchLeadershipWebPart extends BaseClientSideWebPart<INspaBranchLeadershipWebPartProps> {
  private _rest: SpRestService;
  /** Resolved people (undefined while loading). */
  private _leaders: IBranchLeader[];
  /** Picked logins the current _leaders were resolved for. */
  private _resolvedFor: string;

  protected onInit(): Promise<void> {
    this._rest = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    return Promise.resolve();
  }

  public render(): void {
    const key: string = this._pickedKey();
    if (key !== this._resolvedFor) {
      this._resolvedFor = key;
      this._leaders = undefined;
      this._resolve(key);
    }
    const leaders: IBranchLeader[] = this._withOverrides(this._leaders || []);
    const element: React.ReactElement<INspaBranchLeadershipProps> = React.createElement(NspaBranchLeadership, {
      title: this.properties.title,
      leaders,
      message: this._message(leaders)
    });
    // Nobody picked: nothing on the published page, a hint in edit mode
    if (!leaders.length && this._leaders && this.displayMode !== DisplayMode.Edit) {
      ReactDom.unmountComponentAtNode(this.domElement);
      return;
    }
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected onDisplayModeChanged(oldDisplayMode: DisplayMode): void {
    this.render();
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    // The photo field lists the picked people
    if (propertyPath === 'leaders') { this.context.propertyPane.refresh(); }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: strings.PeopleGroupName,
          groupFields: [
            PropertyFieldPeoplePicker('leaders', {
              key: 'leaders',
              label: strings.PeopleLabel,
              context: this.context,
              initialData: this.properties.leaders,
              allowDuplicate: false,
              multiSelect: true,
              principalType: [PrincipalType.Users],
              properties: this.properties,
              onPropertyChange: this.onPropertyPaneFieldChanged.bind(this)
            }),
            PropertyPaneTextField('roles', {
              label: strings.RolesLabel,
              description: strings.RolesHelp,
              multiline: true,
              rows: 3
            }),
            this._photoField()
          ]
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: [PropertyPaneTextField('title', { label: strings.TitleLabel })]
        }]
      }]
    };
  }

  private _picked(): IPropertyFieldGroupOrPerson[] {
    return (this.properties.leaders || []).filter((p: IPropertyFieldGroupOrPerson) => !!p && !!p.login);
  }

  private _pickedKey(): string {
    const logins: string = this._picked().map((p: IPropertyFieldGroupOrPerson) => p.login).join('|');
    return !logins && Environment.type === EnvironmentType.Local ? '#mock' : logins;
  }

  /** Reads the profiles of the picked people, then renders again (unless the selection changed meanwhile). */
  private _resolve(key: string): void {
    const load: Promise<IBranchLeader[]> = key === '#mock'
      ? Promise.resolve(branchLeadersMock())
      : Promise.all(this._picked().map((person: IPropertyFieldGroupOrPerson) => this._leaderOf(person)));
    load.then((leaders: IBranchLeader[]) => {
      if (this._resolvedFor !== key) { return; }
      this._leaders = leaders;
      this.render();
    });
  }

  /** Profile first; the picker data and userphoto.aspx when the User Profile service cannot be read. */
  private _leaderOf(person: IPropertyFieldGroupOrPerson): Promise<IBranchLeader> {
    const fallback: IBranchLeader = {
      name: person.fullName || person.login,
      role: person.jobTitle || '',
      email: person.email,
      photoUrl: this._userPhoto(person)
    };
    return this._rest.getUserProfile(person.login)
      .then((profile: IUserProfileInfo): IBranchLeader => ({
        name: profile.displayName || fallback.name,
        role: profile.jobTitle || fallback.role,
        email: profile.email || fallback.email,
        // The farm resizes the profile picture through userphoto.aspx; PictureUrl is the original
        photoUrl: fallback.photoUrl || profile.pictureUrl
      }))
      .catch(() => fallback);
  }

  private _userPhoto(person: IPropertyFieldGroupOrPerson): string {
    const account: string = person.email || person.login;
    return account
      ? `${this.context.pageContext.web.absoluteUrl}/_layouts/15/userphoto.aspx?size=L&accountname=${encodeURIComponent(account)}`
      : undefined;
  }

  /** Roles typed by the editor (one line per person, empty line = profile job title) and uploaded photos. */
  private _withOverrides(leaders: IBranchLeader[]): IBranchLeader[] {
    const roles: string[] = (this.properties.roles || '').split(/\r?\n/);
    const photos: { [login: string]: string } = this.properties.photos || {};
    const picked: IPropertyFieldGroupOrPerson[] = this._picked();
    return leaders.map((leader: IBranchLeader, index: number): IBranchLeader => {
      const role: string = (roles[index] || '').trim();
      const person: IPropertyFieldGroupOrPerson = picked[index];
      const photo: string = person && photos[person.login];
      return { name: leader.name, role: role || leader.role, photoUrl: photo || leader.photoUrl, email: leader.email };
    });
  }

  /** Photos field: upload / remove a photo for each picked person. */
  private _photoField(): IPropertyPaneField<any> {
    return {
      type: PropertyPaneFieldType.Custom,
      targetProperty: 'photos',
      properties: {
        key: 'leaderPhotos',
        onRender: (elem: HTMLElement, context: any, changeCallback: (targetProperty?: string, newValue?: any) => void) => {
          const element: React.ReactElement<ILeaderPhotosProps> = React.createElement(LeaderPhotos, {
            people: this._picked().map((p: IPropertyFieldGroupOrPerson): ILeaderPhotoPerson => ({ login: p.login, name: p.fullName || p.login })),
            photos: this.properties.photos || {},
            note: Environment.type === EnvironmentType.Local ? strings.PhotosLocal : undefined,
            upload: (file: File, person: ILeaderPhotoPerson) => this._uploadPhoto(file, person),
            onChange: (photos: { [login: string]: string }) => changeCallback('photos', photos)
          });
          ReactDom.render(element, elem);
        },
        onDispose: (elem: HTMLElement) => ReactDom.unmountComponentAtNode(elem)
      }
    };
  }

  /** Scales the photo down (max 480 px) and saves it in Site Assets as leader-<name>-<time>.<ext>; returns its URL. */
  private _uploadPhoto(file: File, person: ILeaderPhotoPerson): Promise<string> {
    const slug: string = (person.name || 'leader').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'leader';
    let image: IPreparedImage;
    return prepareImage(file, 480)
      .catch((e: Error) => {
        throw new Error(e.message === 'size' ? strings.PhotosTooLarge : strings.PhotosNotImage);
      })
      .then((prepared: IPreparedImage) => {
        image = prepared;
        return this._rest.ensureSiteAssetsFolder();
      })
      .then((folder: string) => {
        const name: string = `leader-${slug}-${new Date().getTime()}.${image.extension}`;
        return this._rest.uploadFile(folder, name, image.blob).then(() => `${folder}/${name}`);
      })
      .catch((e: Error) => {
        throw new Error(e.message === strings.PhotosTooLarge || e.message === strings.PhotosNotImage
          ? e.message : `${strings.PhotosUploadError} ${e.message}`);
      });
  }

  private _message(leaders: IBranchLeader[]): string {
    if (!this._leaders) { return strings.Loading; }
    return leaders.length ? undefined : strings.NoPeopleEdit;
  }
}
