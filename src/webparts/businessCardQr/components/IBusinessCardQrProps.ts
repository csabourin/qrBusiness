export interface IBusinessCardQrProps {
  profile: IBusinessCardProfile;
  isLoading: boolean;
  errorMessage: string | undefined;
  isDarkTheme: boolean;
  hasTeamsContext: boolean;
}

export interface IBusinessCardProfile {
  displayName: string;
  givenName: string;
  surname: string;
  jobTitle: string;
  companyName: string;
  department: string;
  email: string;
  businessPhone: string;
  mobilePhone: string;
  officeLocation: string;
  streetAddress: string;
  city: string;
  state: string;
  postalCode: string;
  country: string;
}
