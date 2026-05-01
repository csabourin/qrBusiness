import * as React from 'react';
import styles from './BusinessCardQr.module.scss';
import type { IBusinessCardProfile, IBusinessCardQrProps } from './IBusinessCardQrProps';
import { escape } from '@microsoft/sp-lodash-subset';

/* eslint-disable @typescript-eslint/no-var-requires */
const nccCrownUrl: string = require('../assets/NCC-Crown.png');
/* eslint-enable @typescript-eslint/no-var-requires */

interface IState {
  includeJobTitle: boolean;
  includeBusinessPhone: boolean;
  includeMobilePhone: boolean;
  includeOfficeLocation: boolean;
}

export default class BusinessCardQr extends React.Component<IBusinessCardQrProps, IState> {
  constructor(props: IBusinessCardQrProps) {
    super(props);
    this.state = {
      includeJobTitle: true,
      includeBusinessPhone: true,
      includeMobilePhone: true,
      includeOfficeLocation: true
    };
  }

  public render(): React.ReactElement<IBusinessCardQrProps> {
    const { hasTeamsContext, profile, isLoading, errorMessage } = this.props;
    const vCard = this._buildVCard(profile);
    const qrCodeUrl = this._buildQrCodeUrl(vCard);

    return (
      <section className={`${styles.businessCardQr} ${hasTeamsContext ? styles.teams : ''}`}>

        <div className={styles.qrContainer}>
          <img
            alt={`vCard QR code for ${profile.displayName}`}
            className={styles.qrCode}
            src={qrCodeUrl}
          />
          <img alt="" aria-hidden="true" className={styles.qrLogo} src={nccCrownUrl} />
        </div>

        <p className={styles.caption}>
          Scan with a smartphone camera<br />to save this contact.
        </p>

        <p className={styles.eyebrow}>Virtual Business Card</p>
        <h2 className={styles.name}>{escape(profile.displayName)}</h2>
        {profile.companyName && <p className={styles.meta}>{escape(profile.companyName)}</p>}

        <div className={styles.contactList}>
          {profile.email && this._row('Email', <a href={`mailto:${profile.email}`}>{escape(profile.email)}</a>)}
          {profile.jobTitle && this._optionalRow(
            'Title', profile.jobTitle, 'includeJobTitle', 'includeJobTitle',
            'Include job title in QR code'
          )}
          {profile.businessPhone && this._optionalRow(
            'Work', profile.businessPhone, 'includeBusinessPhone', 'includeBusinessPhone',
            'Include work phone in QR code',
            <a href={`tel:${profile.businessPhone}`}>{escape(profile.businessPhone)}</a>
          )}
          {profile.mobilePhone && this._optionalRow(
            'Mobile', profile.mobilePhone, 'includeMobilePhone', 'includeMobilePhone',
            'Include mobile phone in QR code',
            <a href={`tel:${profile.mobilePhone}`}>{escape(profile.mobilePhone)}</a>
          )}
          {profile.officeLocation && this._optionalRow(
            'Office', profile.officeLocation, 'includeOfficeLocation', 'includeOfficeLocation',
            'Include office location in QR code'
          )}
        </div>

        <div className={styles.actions}>
          <button
            type="button"
            className={styles.primaryBtn}
            onClick={() => this._saveQrCode(qrCodeUrl, profile.displayName)}
          >
            Save QR code
          </button>
          <a
            className={styles.secondaryBtn}
            download={`${this._slug(profile.displayName)}.vcf`}
            href={`data:text/vcard;charset=utf-8,${encodeURIComponent(vCard)}`}
          >
            Download contact
          </a>
        </div>

        {errorMessage && <p className={styles.error}>{escape(errorMessage)}</p>}
        {isLoading && <p className={styles.status}>Loading profile…</p>}
      </section>
    );
  }

  private _row(label: string, value: React.ReactNode): React.ReactElement {
    return (
      <div key={label} className={styles.contactRow}>
        <span className={styles.rowLabel}>{label}</span>
        <span className={styles.rowValue}>{value}</span>
      </div>
    );
  }

  private _optionalRow(
    label: string,
    plainText: string,
    stateKey: keyof IState,
    _id: string,
    ariaLabel: string,
    valueNode?: React.ReactNode
  ): React.ReactElement {
    const included = this.state[stateKey];
    return (
      <div key={label} className={`${styles.contactRow} ${included ? '' : styles.rowDimmed}`}>
        <span className={styles.rowLabel}>{label}</span>
        <span className={styles.rowValue}>
          {valueNode ?? escape(plainText)}
        </span>
        <input
          type="checkbox"
          className={styles.rowToggle}
          checked={included}
          aria-label={ariaLabel}
          onChange={(e) => this.setState({ [stateKey]: e.target.checked } as Pick<IState, keyof IState>)}
        />
      </div>
    );
  }

  private _buildVCard(profile: IBusinessCardProfile): string {
    const { includeJobTitle, includeBusinessPhone, includeMobilePhone, includeOfficeLocation } = this.state;
    const esc = (v: string): string =>
      (v || '').replace(/\\/g, '\\\\').replace(/\n/g, '\\n').replace(/;/g, '\\;').replace(/,/g, '\\,');

    const lines = [
      'BEGIN:VCARD',
      'VERSION:3.0',
      `FN:${esc(profile.displayName)}`,
      `N:${esc(profile.surname)};${esc(profile.givenName)};;;`,
      `EMAIL;TYPE=INTERNET,WORK:${esc(profile.email)}`
    ];

    if (profile.companyName || profile.department) {
      lines.push(`ORG:${esc(profile.companyName)};${esc(profile.department)}`);
    }
    if (includeJobTitle && profile.jobTitle)       lines.push(`TITLE:${esc(profile.jobTitle)}`);
    if (includeBusinessPhone && profile.businessPhone) lines.push(`TEL;TYPE=WORK,VOICE:${esc(profile.businessPhone)}`);
    if (includeMobilePhone && profile.mobilePhone)     lines.push(`TEL;TYPE=CELL,VOICE:${esc(profile.mobilePhone)}`);
    if (includeOfficeLocation && (profile.officeLocation || profile.streetAddress || profile.city)) {
      lines.push(`ADR;TYPE=WORK:;${esc(profile.officeLocation)};${esc(profile.streetAddress)};${esc(profile.city)};${esc(profile.state)};${esc(profile.postalCode)};${esc(profile.country)}`);
    }

    lines.push('END:VCARD');
    return lines.join('\n');
  }

  private _buildQrCodeUrl(vCard: string): string {
    return `https://quickchart.io/qr?size=300&margin=2&ecLevel=H&text=${encodeURIComponent(vCard)}`;
  }

  private _saveQrCode(qrCodeUrl: string, displayName: string): void {
    fetch(qrCodeUrl)
      .then(r => r.blob())
      .then(blob => {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `${this._slug(displayName)}-qr.png`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
      })
      .catch(() => window.open(qrCodeUrl, '_blank'));
  }

  private _slug(displayName: string): string {
    return displayName.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/(^-|-$)/g, '') || 'business-card';
  }
}
