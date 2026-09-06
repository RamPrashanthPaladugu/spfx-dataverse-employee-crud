import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IDataverseCrudOperationsProps {
  context: WebPartContext;
  isDarkTheme: boolean;
  dataverseOrgUrl: string;
}
