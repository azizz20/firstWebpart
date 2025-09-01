import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';

import * as strings from 'ClientsWebPartStrings';
import Clients from './components/Clients';
import { IClientsProps } from './components/IClientsProps';
import { initSP } from './spInit';

export interface IClientsWebPartProps {
  description: string;
}

export default class ClientsWebPart extends BaseClientSideWebPart<IClientsWebPartProps> {

  protected onInit(): Promise<void> {
    initSP(this.context); // ✅ Initialise PnPJS correctement
    return super.onInit();
  }

  public render(): void {
    const element: React.ReactElement<IClientsProps> = React.createElement(
      Clients,
      {
        description: this.properties.description,
        isDarkTheme: false,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );

    ReactDom.render(element, this.domElement);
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
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', { label: strings.DescriptionFieldLabel })
              ]
            }
          ]
        }
      ]
    };
  }
}
