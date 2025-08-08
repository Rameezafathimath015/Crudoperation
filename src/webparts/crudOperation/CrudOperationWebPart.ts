import * as React from 'react';
import * as ReactDom from 'react-dom';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart, WebPartContext } from '@microsoft/sp-webpart-base';

import CrudOperation from './components/CrudOperation';
import { ICrudOperationProps } from './components/ICrudOperationProps';
import { Version } from '@microsoft/sp-core-library';
import { getSP } from '../../utils/pnpjsConfig';
import {
  PropertyFieldListPicker,
  PropertyFieldListPickerOrderBy,
} from "@pnp/spfx-property-controls";

export interface ICrudOperationWebPartProps {
  webPartTitle: string;
  listName: string;
  context: WebPartContext;
}

export default class CrudOperationWebPart extends BaseClientSideWebPart<ICrudOperationWebPartProps> {
  public render(): void {
    const element: React.ReactElement<ICrudOperationProps> = React.createElement(
      CrudOperation,
      {
        webPartTitle: this.properties.webPartTitle,
        listName: this.properties.listName,
        context: this.context
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected async onInit(): Promise<void> {
    getSP(this.context);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse("1.0");
  }

  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }


  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: "Web part configure"
          },
          groups: [
            {
              groupName: "Basic Name",
              groupFields: [
                PropertyPaneTextField('webPartTitle', {
                  label: "Web Part Title"
                }),
                PropertyFieldListPicker('listName', {
                  label: "Select Crud list",
                  selectedList: this.properties.listName,
                  includeHidden: false,
                  orderBy: PropertyFieldListPickerOrderBy.Title,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  // eslint-disable-next-line @typescript-eslint/no-explicit-any
                  context: this.context as any,
                  key: "listPickerFieldId",
                 
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
