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

import * as strings from 'HeroWelcomeWebPartStrings';
import HeroWelcome, { type HeroStyle, type SearchScope, type IHeroWelcomeProps } from './components/HeroWelcome';
import { applyThemeVariables } from '../../common/theme';
import { graphGet } from '../../common/graph';

export interface IHeroWelcomeWebPartProps {
  greeting: string;
  subtitle: string;
  showDate: boolean;
  showSearch: boolean;
  searchScope: SearchScope;
  customSearchUrl: string;
  searchPlaceholder: string;
  links: string;
  heroStyle: HeroStyle;
}

export default class HeroWelcomeWebPart extends BaseClientSideWebPart<IHeroWelcomeWebPartProps> {
  private _root: Root | undefined;
  private _firstName: string = '';

  protected async onInit(): Promise<void> {
    this._firstName = this.context.pageContext.user.displayName.split(/\s+/)[0] || '';
    try {
      const client = await this.context.msGraphClientFactory.getClient('3');
      const me = await graphGet<{ givenName?: string }>(client, '/me?$select=givenName');
      if (me.givenName) {
        this._firstName = me.givenName;
      }
    } catch {
      // Ohne Graph bleibt der Vorname aus dem Anzeigenamen
    }
  }

  public render(): void {
    const props: IHeroWelcomeProps = {
      ...this.properties,
      firstName: this._firstName,
      locale: this.context.pageContext.cultureInfo.currentUICultureName,
      webUrl: this.context.pageContext.web.absoluteUrl
    };
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(React.createElement(HeroWelcome, props));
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
              groupName: strings.GroupContent,
              groupFields: [
                PropertyPaneTextField('greeting', {
                  label: strings.GreetingLabel,
                  description: strings.GreetingDescription
                }),
                PropertyPaneTextField('subtitle', { label: strings.SubtitleLabel, multiline: true }),
                PropertyPaneToggle('showDate', { label: strings.ShowDateLabel }),
                PropertyPaneDropdown('heroStyle', {
                  label: strings.StyleLabel,
                  options: [
                    { key: 'section', text: strings.StyleSection },
                    { key: 'accent', text: strings.StyleAccent },
                    { key: 'card', text: strings.StyleCard }
                  ]
                })
              ]
            },
            {
              groupName: strings.GroupSearch,
              groupFields: [
                PropertyPaneToggle('showSearch', { label: strings.ShowSearchLabel }),
                PropertyPaneDropdown('searchScope', {
                  label: strings.SearchScopeLabel,
                  disabled: !this.properties.showSearch,
                  options: [
                    { key: 'tenant', text: strings.ScopeTenant },
                    { key: 'site', text: strings.ScopeSite },
                    { key: 'custom', text: strings.ScopeCustom }
                  ]
                }),
                PropertyPaneTextField('customSearchUrl', {
                  label: strings.CustomSearchUrlLabel,
                  description: strings.CustomSearchUrlDescription,
                  disabled: !this.properties.showSearch || this.properties.searchScope !== 'custom'
                }),
                PropertyPaneTextField('searchPlaceholder', {
                  label: strings.SearchPlaceholderLabel,
                  disabled: !this.properties.showSearch
                })
              ]
            },
            {
              groupName: strings.GroupLinks,
              groupFields: [
                PropertyPaneTextField('links', {
                  label: strings.LinksLabel,
                  description: strings.LinksDescription,
                  multiline: true,
                  rows: 8
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
