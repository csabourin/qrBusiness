import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { type MSGraphClientV3 } from '@microsoft/sp-http';

import * as strings from 'BusinessCardQrWebPartStrings';
import BusinessCardQr from './components/BusinessCardQr';
import { IBusinessCardProfile, IBusinessCardQrProps } from './components/IBusinessCardQrProps';

export interface IBusinessCardQrWebPartProps {
  reserved?: never;
}

interface IGraphUserProfile {
  displayName?: string;
  givenName?: string;
  surname?: string;
  jobTitle?: string;
  companyName?: string;
  department?: string;
  mail?: string;
  userPrincipalName?: string;
  businessPhones?: string[];
  mobilePhone?: string;
  officeLocation?: string;
  streetAddress?: string;
  city?: string;
  state?: string;
  postalCode?: string;
  country?: string;
}

export default class BusinessCardQrWebPart extends BaseClientSideWebPart<IBusinessCardQrWebPartProps> {
  private _isDarkTheme: boolean = false;
  private _profile: IBusinessCardProfile = this._emptyProfile();
  private _isLoading: boolean = true;
  private _errorMessage: string | undefined;

  public render(): void {
    const element: React.ReactElement<IBusinessCardQrProps> = React.createElement(
      BusinessCardQr,
      {
        profile: this._profile,
        isLoading: this._isLoading,
        errorMessage: this._errorMessage,
        isDarkTheme: this._isDarkTheme,
        hasTeamsContext: !!(this.context.sdks && this.context.sdks.microsoftTeams)
      }
    );
    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    try {
      this._profile = this._fallbackProfile();
    } catch {
      this._profile = this._emptyProfile();
    }
    return Promise.resolve()
      .then(() => this._loadProfile())
      .catch((error: unknown) => {
        console.error('[BusinessCardQr] onInit() caught:', error);
        this._errorMessage = this._extractMessage(error);
        this._isLoading = false;
      });
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) return;
    this._isDarkTheme = !!currentTheme.isInverted;
    const { semanticColors } = currentTheme;
    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: []
      }]
    };
  }

  private _loadProfile(): Promise<void> {
    return this.context.msGraphClientFactory
      .getClient('3')
      .then((client: MSGraphClientV3) =>
        client.api('/me')
          .select('displayName,givenName,surname,jobTitle,companyName,department,mail,userPrincipalName,businessPhones,mobilePhone,officeLocation,streetAddress,city,state,postalCode,country')
          .get()
      )
      .then((user: IGraphUserProfile) => {
        this._profile = this._mapGraphUser(user);
      })
      .catch((error: unknown) => {
        console.error('[BusinessCardQr] Graph error:', error);
        this._errorMessage = `Profile could not be loaded from Microsoft Graph. ${this._extractMessage(error)}`;
      })
      .then(() => {
        this._isLoading = false;
      });
  }

  private _extractMessage(error: unknown): string {
    if (typeof error === 'string') return error;
    if (error instanceof Error) return error.message;
    if (typeof error === 'object' && error !== null && 'message' in error) {
      return String((error as { message: unknown }).message);
    }
    return JSON.stringify(error);
  }

  private _mapGraphUser(user: IGraphUserProfile): IBusinessCardProfile {
    return {
      displayName: user.displayName || this.context.pageContext.user.displayName || 'Business card',
      givenName: user.givenName || '',
      surname: user.surname || '',
      jobTitle: user.jobTitle || '',
      companyName: user.companyName || '',
      department: user.department || '',
      email: user.mail || user.userPrincipalName || this.context.pageContext.user.email || '',
      businessPhone: user.businessPhones && user.businessPhones.length > 0 ? user.businessPhones[0] : '',
      mobilePhone: user.mobilePhone || '',
      officeLocation: user.officeLocation || '',
      streetAddress: user.streetAddress || '',
      city: user.city || '',
      state: user.state || '',
      postalCode: user.postalCode || '',
      country: user.country || ''
    };
  }

  private _fallbackProfile(): IBusinessCardProfile {
    return {
      ...this._emptyProfile(),
      displayName: this.context.pageContext.user.displayName || 'Business card',
      email: this.context.pageContext.user.email || ''
    };
  }

  private _emptyProfile(): IBusinessCardProfile {
    return {
      displayName: 'Business card',
      givenName: '', surname: '', jobTitle: '', companyName: '', department: '',
      email: '', businessPhone: '', mobilePhone: '', officeLocation: '',
      streetAddress: '', city: '', state: '', postalCode: '', country: ''
    };
  }
}
