import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import DataverseCrudOperations from './components/DataverseCrudOperations';
import { IDataverseCrudOperationsProps } from './components/IDataverseCrudOperationsProps';

export interface IDataverseCrudOperationsWebPartProps {
  dataverseOrgUrl: string;
}

export default class DataverseCrudOperationsWebPart extends BaseClientSideWebPart<IDataverseCrudOperationsWebPartProps> {

  private _isDarkTheme: boolean = false;

  public render(): void {
    const element: React.ReactElement<IDataverseCrudOperationsProps> = React.createElement(
      DataverseCrudOperations,
      {
        context: this.context,
        isDarkTheme: this._isDarkTheme,
        dataverseOrgUrl: this.properties.dataverseOrgUrl
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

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
      pages: [
        {
          header: {
            description: 'Connect this web part to your Dataverse environment'
          },
          groups: [
            {
              groupName: 'Dataverse connection',
              groupFields: [
                PropertyPaneTextField('dataverseOrgUrl', {
                  label: 'Dataverse environment URL',
                  description: 'e.g. https://your-org.crm.dynamics.com',
                  placeholder: 'https://your-org.crm.dynamics.com'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
