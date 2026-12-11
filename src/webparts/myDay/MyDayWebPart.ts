import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
  PropertyPaneSlider
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import type { MSGraphClientV3 } from '@microsoft/sp-http';

import * as strings from 'MyDayWebPartStrings';
import MyDay, { type IMyDayProps } from './components/MyDay';
import { applyThemeVariables } from '../../common/theme';

export interface IMyDayWebPartProps {
  title: string;
  showCalendar: boolean;
  showTasks: boolean;
  includePlanner: boolean;
  includeTodo: boolean;
  daysAhead: number;
  maxEvents: number;
  maxTasks: number;
  boxed: boolean;
}

export default class MyDayWebPart extends BaseClientSideWebPart<IMyDayWebPartProps> {
  private _root: Root | undefined;
  private _client: Promise<MSGraphClientV3> | undefined;

  private _getClient = (): Promise<MSGraphClientV3> => {
    if (!this._client) {
      this._client = this.context.msGraphClientFactory.getClient('3');
    }
    return this._client;
  };

  public render(): void {
    const props: IMyDayProps = {
      ...this.properties,
      locale: this.context.pageContext.cultureInfo.currentUICultureName,
      getClient: this._getClient
    };
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(React.createElement(MyDay, props));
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

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.GroupGeneral,
              groupFields: [
                PropertyPaneTextField('title', { label: strings.TitleLabel }),
                PropertyPaneToggle('boxed', { label: strings.BoxedLabel })
              ]
            },
            {
              groupName: strings.GroupCalendar,
              groupFields: [
                PropertyPaneToggle('showCalendar', { label: strings.ShowCalendarLabel }),
                PropertyPaneSlider('daysAhead', {
                  label: strings.DaysAheadLabel,
                  min: 0,
                  max: 7,
                  disabled: !this.properties.showCalendar
                }),
                PropertyPaneSlider('maxEvents', {
                  label: strings.MaxEventsLabel,
                  min: 1,
                  max: 20,
                  disabled: !this.properties.showCalendar
                })
              ]
            },
            {
              groupName: strings.GroupTasks,
              groupFields: [
                PropertyPaneToggle('showTasks', { label: strings.ShowTasksLabel }),
                PropertyPaneToggle('includePlanner', {
                  label: strings.IncludePlannerLabel,
                  disabled: !this.properties.showTasks
                }),
                PropertyPaneToggle('includeTodo', {
                  label: strings.IncludeTodoLabel,
                  disabled: !this.properties.showTasks
                }),
                PropertyPaneSlider('maxTasks', {
                  label: strings.MaxTasksLabel,
                  min: 1,
                  max: 20,
                  disabled: !this.properties.showTasks
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
