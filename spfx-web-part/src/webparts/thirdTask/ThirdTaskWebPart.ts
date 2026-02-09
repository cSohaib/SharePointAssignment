import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { HttpClient, SPHttpClient } from '@microsoft/sp-http';

import * as strings from 'ThirdTaskWebPartStrings';
import ThirdTask from './components/ThirdTask';
import { IThirdTaskProps } from './components/IThirdTaskProps';

export interface IThirdTaskWebPartProps {
  description: string;
  listTitle: string;
  azureFunctionUrl: string;
}

export default class ThirdTaskWebPart extends BaseClientSideWebPart<IThirdTaskWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _thirdItemTitle: string | null = null;
  private _isLoading: boolean = false;
  private _errorMessage: string | null = null;
  private _functionResult: string | null = null;
  private _functionError: string | null = null;
  private _isFunctionLoading: boolean = false;

  public render(): void {
    const element: React.ReactElement<IThirdTaskProps> = React.createElement(
      ThirdTask,
      {
        description: this.properties.description,
        listTitle: this.properties.listTitle,
        thirdItemTitle: this._thirdItemTitle,
        azureFunctionUrl: this.properties.azureFunctionUrl,
        functionResult: this._functionResult,
        functionError: this._functionError,
        isFunctionLoading: this._isFunctionLoading,
        isLoading: this._isLoading,
        errorMessage: this._errorMessage,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
      return this._loadThirdItem();
    });
  }

  protected onAfterPropertyPaneChangesApplied(): void {
    void this._loadThirdItem();
  }

  private async _loadThirdItem(): Promise<void> {
    const listTitle = (this.properties.listTitle || '').trim();
    if (!listTitle) {
      this._thirdItemTitle = null;
      this._errorMessage = null;
      this._isLoading = false;
      this._functionResult = null;
      this._functionError = null;
      this._isFunctionLoading = false;
      this.render();
      return;
    }

    this._isLoading = true;
    this._errorMessage = null;
    this._thirdItemTitle = null;
    this.render();

    const escapedListTitle = listTitle.replace(/'/g, "''");
    const encodedListTitle = encodeURIComponent(escapedListTitle);
    const requestUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/GetByTitle('${encodedListTitle}')/items?$select=Id,Title&$orderby=Id asc&$top=3`;

    try {
      const response = await this.context.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1);
      if (!response.ok) {
        throw new Error(`Request failed (${response.status} ${response.statusText})`);
      }

      const data = await response.json() as { value: Array<{ Id: number; Title: string | null }> };
      if (!data.value || data.value.length < 3) {
        throw new Error('The list has fewer than 3 items.');
      }

      this._thirdItemTitle = data.value[2].Title || '(no title)';
      this._errorMessage = null;
      await this._callAzureFunction(this._thirdItemTitle);
    } catch (error) {
      this._thirdItemTitle = null;
      this._errorMessage = error instanceof Error ? error.message : 'Unknown error';
      this._functionResult = null;
      this._functionError = null;
    } finally {
      this._isLoading = false;
      this.render();
    }
  }

  private async _callAzureFunction(thirdItemTitle: string): Promise<void> {
    const functionUrl = (this.properties.azureFunctionUrl || '').trim();
    if (!functionUrl) {
      this._functionResult = null;
      this._functionError = null;
      this._isFunctionLoading = false;
      return;
    }

    this._isFunctionLoading = true;
    this._functionError = null;
    this._functionResult = null;
    this.render();

    try {
      const response = await this.context.httpClient.post(functionUrl, HttpClient.configurations.v1, {
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({ value: thirdItemTitle })
      });

      if (!response.ok) {
        throw new Error(`Function request failed (${response.status} ${response.statusText})`);
      }

      const contentType = response.headers.get('content-type') || '';
      if (contentType.includes('application/json')) {
        const json = await response.json() as unknown;
        this._functionResult = this._formatFunctionResult(json);
      } else {
        this._functionResult = await response.text();
      }
    } catch (error) {
      this._functionResult = null;
      this._functionError = error instanceof Error ? error.message : 'Unknown error';
    } finally {
      this._isFunctionLoading = false;
      this.render();
    }
  }

  private _formatFunctionResult(value: unknown): string {
    if (typeof value === 'string') {
      return value;
    }

    if (value && typeof value === 'object') {
      const record = value as Record<string, unknown>;
      if (typeof record.result === 'string') {
        return record.result;
      }
      if (typeof record.message === 'string') {
        return record.message;
      }
    }

    try {
      return JSON.stringify(value);
    } catch {
      return String(value);
    }
  }

  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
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
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                }),
                PropertyPaneTextField('listTitle', {
                  label: strings.ListTitleFieldLabel
                }),
                PropertyPaneTextField('azureFunctionUrl', {
                  label: strings.AzureFunctionUrlFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
