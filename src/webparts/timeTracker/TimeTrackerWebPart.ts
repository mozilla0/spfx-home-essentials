import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'TimeTrackerWebPartStrings';
import TimeTracker, { type ITimeTrackerProps } from './components/TimeTracker';
import { type AuthMode, DemoTimeApi, type ITimeApi, RestTimeApi } from './services/TimeApi';
import { applyThemeVariables } from '../../common/theme';

export interface ITimeTrackerWebPartProps {
  title: string;
  boxed: boolean;
  apiUrl: string;
  authMode: AuthMode;
  resource: string;
  appName: string;
  appUrl: string;
  showEntries: boolean;
}

export default class TimeTrackerWebPart extends BaseClientSideWebPart<ITimeTrackerWebPartProps> {
  private _root: Root | undefined;
  private _api: ITimeApi | undefined;
  private _apiKey: string = '';

  private _getApi(): { api: ITimeApi; isDemo: boolean } {
    const url = (this.properties.apiUrl || '').trim();
    const isDemo = !/^https:\/\//i.test(url);
    const key = [url, this.properties.authMode, this.properties.resource].join('|');
    if (!this._api || key !== this._apiKey) {
      this._apiKey = key;
      this._api = isDemo
        ? new DemoTimeApi()
        : new RestTimeApi(this.context, url, this.properties.authMode, (this.properties.resource || '').trim());
    }
    return { api: this._api, isDemo };
  }

  public render(): void {
    const { api, isDemo } = this._getApi();
    const props: ITimeTrackerProps = {
      title: this.properties.title,
      boxed: this.properties.boxed,
      showEntries: this.properties.showEntries,
      appName: this.properties.appName,
      appUrl: /^https:\/\//i.test(this.properties.appUrl || '') ? this.properties.appUrl : '',
      isDemo,
      api
    };
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(React.createElement(TimeTracker, props));
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    applyThemeVariables(this.domElement, currentTheme);
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const httpsOnly = (value: string): string =>
      !value || /^https:\/\//i.test(value.trim()) ? '' : strings.ErrorHttps;

    return {
      pages: [
        {
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.GroupGeneral,
              groupFields: [
                PropertyPaneTextField('title', { label: strings.TitleLabel }),
                PropertyPaneToggle('boxed', { label: strings.BoxedLabel }),
                PropertyPaneToggle('showEntries', { label: strings.ShowEntriesLabel })
              ]
            },
            {
              groupName: strings.GroupConnection,
              groupFields: [
                PropertyPaneTextField('apiUrl', {
                  label: strings.ApiUrlLabel,
                  description: strings.ApiUrlDescription,
                  onGetErrorMessage: httpsOnly
                }),
                PropertyPaneDropdown('authMode', {
                  label: strings.AuthModeLabel,
                  options: [
                    { key: 'aad', text: strings.AuthAad },
                    { key: 'none', text: strings.AuthNone }
                  ]
                }),
                PropertyPaneTextField('resource', {
                  label: strings.ResourceLabel,
                  description: strings.ResourceDescription,
                  disabled: this.properties.authMode !== 'aad'
                })
              ]
            },
            {
              groupName: strings.GroupApp,
              groupFields: [
                PropertyPaneTextField('appName', { label: strings.AppNameLabel }),
                PropertyPaneTextField('appUrl', {
                  label: strings.AppUrlLabel,
                  onGetErrorMessage: httpsOnly
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
