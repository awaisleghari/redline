import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { validateAllManifests, validateManifestXml } from '../../scripts/validate-manifests';

const ROOT = join(import.meta.dirname, '..', '..');

const VALID_WORD_XML = `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp
  xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
  xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
  xsi:type="TaskPaneApp">
  <Id>8a4b7d92-3c1e-4f6a-9b25-7e10c4a82d11</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>Redline</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="Redline"/>
  <Description DefaultValue="Compare Word and PDF drafts in your browser."/>
  <IconUrl DefaultValue="https://useredline.dev/addin/icons/icon-32.png"/>
  <HighResolutionIconUrl DefaultValue="https://useredline.dev/addin/icons/icon-64.png"/>
  <SupportUrl DefaultValue="https://useredline.dev/docs"/>
  <Hosts>
    <Host Name="Document"/>
  </Hosts>
  <DefaultSettings>
    <SourceLocation DefaultValue="https://useredline.dev/addin/"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="Redline.Group">
                <Label resid="Redline.GroupLabel"/>
                <Icon>
                  <bt:Image size="16" resid="Redline.Icon16"/>
                  <bt:Image size="32" resid="Redline.Icon32"/>
                  <bt:Image size="80" resid="Redline.Icon80"/>
                </Icon>
                <Control xsi:type="Button" id="Redline.CompareButton">
                  <Label resid="Redline.ButtonLabel"/>
                  <Supertip>
                    <Title resid="Redline.ButtonLabel"/>
                    <Description resid="Redline.ButtonDesc"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Redline.Icon16"/>
                    <bt:Image size="32" resid="Redline.Icon32"/>
                    <bt:Image size="80" resid="Redline.Icon80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>Redline.Taskpane</TaskpaneId>
                    <SourceLocation resid="Redline.Taskpane.Url"/>
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="Redline.Icon16" DefaultValue="https://useredline.dev/addin/icons/icon-16.png"/>
        <bt:Image id="Redline.Icon32" DefaultValue="https://useredline.dev/addin/icons/icon-32.png"/>
        <bt:Image id="Redline.Icon80" DefaultValue="https://useredline.dev/addin/icons/icon-80.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Redline.Taskpane.Url" DefaultValue="https://useredline.dev/addin/"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="Redline.GroupLabel" DefaultValue="Redline"/>
        <bt:String id="Redline.ButtonLabel" DefaultValue="Compare"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="Redline.ButtonDesc" DefaultValue="Compare drafts in your browser."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>`;

describe('Office Add-In manifest validator', () => {
  it('passes all committed manifests in public/addin/', () => {
    const result = validateAllManifests(ROOT);
    expect(result.checked.length).toBeGreaterThanOrEqual(1);
    expect(result.checked.some((f) => f.endsWith('word-manifest.xml'))).toBe(true);
    expect(result.errors).toEqual([]);
  });

  it('catches malformed XML', () => {
    const errors = validateManifestXml('<OfficeApp><Id>broken</OfficeApp>', 'word-manifest.xml', ROOT);
    expect(errors.length).toBeGreaterThan(0);
  });

  it('catches invalid UUID Id', () => {
    const xml = VALID_WORD_XML.replace('8a4b7d92-3c1e-4f6a-9b25-7e10c4a82d11', 'not-a-uuid');
    expect(validateManifestXml(xml, 'word-manifest.xml', ROOT).join('\n')).toMatch(/UUID/i);
  });

  it('catches non-HTTPS and localhost URLs', () => {
    const httpXml = VALID_WORD_XML.replace('https://useredline.dev/addin/', 'http://useredline.dev/addin/');
    expect(validateManifestXml(httpXml, 'word-manifest.xml', ROOT).join('\n')).toMatch(/HTTPS/i);

    const localXml = VALID_WORD_XML.replace('https://useredline.dev/addin/', 'https://localhost:5173/addin/');
    expect(validateManifestXml(localXml, 'word-manifest.xml', ROOT).join('\n')).toMatch(/localhost/i);
  });

  it('catches missing icon files and broken resid references', () => {
    const missingIcon = VALID_WORD_XML.replace('icon-16.png', 'icon-missing-16.png');
    expect(validateManifestXml(missingIcon, 'word-manifest.xml', ROOT).join('\n')).toMatch(/icon/i);

    const brokenResid = VALID_WORD_XML.replace('resid="Redline.Taskpane.Url"', 'resid="Redline.NoSuchUrl"');
    expect(validateManifestXml(brokenResid, 'word-manifest.xml', ROOT).join('\n')).toMatch(/resid/i);
  });

  it('catches overlong ShortStrings (>32) and LongStrings (>250)', () => {
    const longShort = VALID_WORD_XML.replace('DefaultValue="Compare"', `DefaultValue="${'A'.repeat(33)}"`);
    expect(validateManifestXml(longShort, 'word-manifest.xml', ROOT).join('\n')).toMatch(/ShortString/i);

    const longLong = VALID_WORD_XML.replace('DefaultValue="Compare drafts in your browser."', `DefaultValue="${'B'.repeat(251)}"`);
    expect(validateManifestXml(longLong, 'word-manifest.xml', ROOT).join('\n')).toMatch(/LongString/i);
  });

  it('catches non-HTTPS and localhost <AppDomain> entries', () => {
    const httpDomain = VALID_WORD_XML.replace(
      '<Hosts>',
      '<AppDomains><AppDomain>http://useredline.dev</AppDomain></AppDomains><Hosts>',
    );
    expect(validateManifestXml(httpDomain, 'word-manifest.xml', ROOT).join('\n')).toMatch(/<AppDomain>.*HTTPS/i);

    const localDomain = VALID_WORD_XML.replace(
      '<Hosts>',
      '<AppDomains><AppDomain>https://localhost:5173</AppDomain></AppDomains><Hosts>',
    );
    expect(validateManifestXml(localDomain, 'word-manifest.xml', ROOT).join('\n')).toMatch(/<AppDomain>.*localhost/i);
  });

  it('catches missing Word Host Document or ReadWriteDocument permissions', () => {
    const noHost = VALID_WORD_XML.replace('<Host Name="Document"/>', '');
    expect(validateManifestXml(noHost, 'word-manifest.xml', ROOT).join('\n')).toMatch(/Document/);

    const badPerm = VALID_WORD_XML.replace('ReadWriteDocument', 'ReadDocument');
    expect(validateManifestXml(badPerm, 'word-manifest.xml', ROOT).join('\n')).toMatch(/ReadWriteDocument/);
  });
});
