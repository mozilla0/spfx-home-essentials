import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
  PropertyPaneSlider,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import type { MSGraphClientV3 } from '@microsoft/sp-http';

import * as strings from 'TeamPeopleWebPartStrings';
import TeamPeople, { type ITeamPeopleProps } from './components/TeamPeople';
import type { JoinDateField, PeopleSource } from './services/TeamService';
import { applyThemeVariables } from '../../common/theme';

export interface ITeamPeopleWebPartProps {
  title: string;
  boxed: boolean;
  source: PeopleSource;
  groupId: string;
  showNewJoiners: boolean;
  joinDateField: JoinDateField;
  newJoinerDays: number;
  showUpcomingStarts: boolean;
  showBirthdays: boolean;
  birthdayDays: number;
  maxUsers: number;
  maxItems: number;
}

export default class TeamPeopleWebPart extends BaseClientSideWebPart<ITeamPeopleWebPartProps> {
  private _root: Root | undefined;
  private _client: Promise<MSGraphClientV3> | undefined;

  private _getClient = (): Promise<MSGraphClientV3> => {
    if (!this._client) {
      this._client = this.context.msGraphClientFactory.getClient('3');
    }
    return this._client;
  };

  public render(): void {
    const props: ITeamPeopleProps = {
      ...this.properties,
      locale: this.context.pageContext.cultureInfo.currentUICultureName,
      webUrl: this.context.pageContext.web.absoluteUrl,
      getClient: this._getClient
    };
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(React.createElement(TeamPeople, props));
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

  /** Änderungen am Gruppenfeld erst übernehmen, wenn «Anwenden» gedrückt wird. */
  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const p = this.properties;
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
                PropertyPaneDropdown('source', {
                  label: strings.SourceLabel,
                  options: [
                    { key: 'tenant', text: strings.SourceTenant },
                    { key: 'group', text: strings.SourceGroup }
                  ]
                }),
                PropertyPaneTextField('groupId', {
                  label: strings.GroupIdLabel,
                  description: strings.GroupIdDescription,
                  disabled: p.source !== 'group'
                }),
                PropertyPaneSlider('maxItems', { label: strings.MaxItemsLabel, min: 1, max: 20 })
              ]
            },
            {
              groupName: strings.GroupNewJoiners,
              groupFields: [
                PropertyPaneToggle('showNewJoiners', { label: strings.ShowNewJoinersLabel }),
                PropertyPaneDropdown('joinDateField', {
                  label: strings.JoinDateFieldLabel,
                  disabled: !p.showNewJoiners,
                  options: [
                    { key: 'employeeHireDate', text: strings.JoinDateHire },
                    { key: 'createdDateTime', text: strings.JoinDateCreated }
                  ]
                }),
                PropertyPaneSlider('newJoinerDays', {
                  label: strings.NewJoinerDaysLabel,
                  min: 7,
                  max: 90,
                  step: 1,
                  disabled: !p.showNewJoiners
                }),
                PropertyPaneToggle('showUpcomingStarts', {
                  label: strings.ShowUpcomingStartsLabel,
                  disabled: !p.showNewJoiners || p.joinDateField !== 'employeeHireDate'
                })
              ]
            },
            {
              groupName: strings.GroupBirthdays,
              groupFields: [
                PropertyPaneToggle('showBirthdays', { label: strings.ShowBirthdaysLabel }),
                PropertyPaneSlider('birthdayDays', {
                  label: strings.BirthdayDaysLabel,
                  min: 0,
                  max: 30,
                  disabled: !p.showBirthdays
                }),
                PropertyPaneSlider('maxUsers', {
                  label: strings.MaxUsersLabel,
                  min: 50,
                  max: 3000,
                  step: 50,
                  disabled: !p.showBirthdays
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
