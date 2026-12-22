import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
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
  <AppDomains>
    <AppDomain>https://useredline.dev</AppDomain>
  </AppDomains>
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

const VALID_OUTLOOK_XML = `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp
  xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
  xmlns:mailappor="http://schemas.microsoft.com/office/mailappversionoverrides/1.0"
  xsi:type="MailApp">
  <Id>4f29c810-7b64-4d8e-a132-9c5e3a71f402</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>Redline</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="Redline"/>
  <Description DefaultValue="Compare Word and PDF email attachments locally."/>
  <IconUrl DefaultValue="https://useredline.dev/addin/icons/icon-64.png"/>
  <HighResolutionIconUrl DefaultValue="https://useredline.dev/addin/icons/icon-128.png"/>
  <SupportUrl DefaultValue="https://useredline.dev/docs/word-and-outlook"/>
  <AppDomains>
    <AppDomain>https://useredline.dev</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Mailbox"/>
  </Hosts>
  <Requirements>
    <Sets>
      <Set Name="Mailbox" MinVersion="1.8"/>
    </Sets>
  </Requirements>
  <FormSettings>
    <Form xsi:type="ItemRead">
      <DesktopSettings>
        <SourceLocation DefaultValue="https://useredline.dev/addin/"/>
        <RequestedHeight>450</RequestedHeight>
      </DesktopSettings>
    </Form>
    <Form xsi:type="ItemEdit">
      <DesktopSettings>
        <SourceLocation DefaultValue="https://useredline.dev/addin/"/>
      </DesktopSettings>
    </Form>
  </FormSettings>
  <Permissions>ReadWriteItem</Permissions>
  <Rule xsi:type="RuleCollection" Mode="Or">
    <Rule xsi:type="ItemIs" ItemType="Message" FormType="Read"/>
    <Rule xsi:type="ItemIs" ItemType="Message" FormType="Edit"/>
  </Rule>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="MailHost">
        <DesktopFormFactor>
          <ExtensionPoint xsi:type="MessageReadCommandSurface">
            <OfficeTab id="TabDefault">
              <Group id="Redline.ReadGroup">
                <Label resid="Redline.GroupLabel"/>
                <Control xsi:type="Button" id="Redline.ReadButton">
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
                    <SourceLocation resid="Redline.Taskpane.Url"/>
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
          <ExtensionPoint xsi:type="MessageComposeCommandSurface">
            <OfficeTab id="TabDefault">
              <Group id="Redline.ComposeGroup">
                <Label resid="Redline.GroupLabel"/>
                <Control xsi:type="Button" id="Redline.ComposeButton">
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
        <bt:String id="Redline.ButtonLabel" DefaultValue="Redline"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="Redline.ButtonDesc" DefaultValue="Compare email attachments locally."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>`;

describe('Office Add-In manifest validator', () => {
  it('passes all committed manifests in public/addin/ (Word + Outlook)', () => {
    const result = validateAllManifests(ROOT);
    expect(result.checked.some((f) => f.endsWith('word-manifest.xml'))).toBe(true);
    expect(result.checked.some((f) => f.endsWith('outlook-manifest.xml'))).toBe(true);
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

  it('catches non-HTTPS, localhost, and missing <AppDomain> entries and missing <IconUrl>', () => {
    const httpDomain = VALID_WORD_XML.replace(
      '<AppDomain>https://useredline.dev</AppDomain>',
      '<AppDomain>http://useredline.dev</AppDomain>',
    );
    expect(validateManifestXml(httpDomain, 'word-manifest.xml', ROOT).join('\n')).toMatch(/<AppDomain>.*HTTPS/i);

    const localDomain = VALID_WORD_XML.replace(
      '<AppDomain>https://useredline.dev</AppDomain>',
      '<AppDomain>https://localhost:5173</AppDomain>',
    );
    expect(validateManifestXml(localDomain, 'word-manifest.xml', ROOT).join('\n')).toMatch(/<AppDomain>.*localhost/i);

    const noDomains = VALID_WORD_XML.replace(/<AppDomains>[\s\S]*?<\/AppDomains>/, '');
    expect(validateManifestXml(noDomains, 'word-manifest.xml', ROOT).join('\n')).toMatch(/Missing required <AppDomain>/i);

    const noIcon = VALID_WORD_XML.replace(/<IconUrl\b[^>]*\/>/, '');
    expect(validateManifestXml(noIcon, 'word-manifest.xml', ROOT).join('\n')).toMatch(/Missing required <IconUrl>/i);
  });

  it('catches missing Word Host Document or ReadWriteDocument permissions', () => {
    const noHost = VALID_WORD_XML.replace('<Host Name="Document"/>', '');
    expect(validateManifestXml(noHost, 'word-manifest.xml', ROOT).join('\n')).toMatch(/Document/);

    const badPerm = VALID_WORD_XML.replace('ReadWriteDocument', 'ReadDocument');
    expect(validateManifestXml(badPerm, 'word-manifest.xml', ROOT).join('\n')).toMatch(/ReadWriteDocument/);
  });

  it('validates Outlook MailApp host, permissions, ItemEdit form, 64/128 icons, and Read/Compose command surfaces', () => {
    expect(validateManifestXml(VALID_OUTLOOK_XML, 'outlook-manifest.xml', ROOT)).toEqual([]);

    const noMailbox = VALID_OUTLOOK_XML.replace('<Host Name="Mailbox"/>', '');
    expect(validateManifestXml(noMailbox, 'outlook-manifest.xml', ROOT).join('\n')).toMatch(/Mailbox/);

    const badPerm = VALID_OUTLOOK_XML.replace('ReadWriteItem', 'ReadItem');
    expect(validateManifestXml(badPerm, 'outlook-manifest.xml', ROOT).join('\n')).toMatch(/ReadWriteItem/);

    const noItemEdit = VALID_OUTLOOK_XML.replace(/<Form xsi:type="ItemEdit">[\s\S]*?<\/Form>/, '');
    expect(validateManifestXml(noItemEdit, 'outlook-manifest.xml', ROOT).join('\n')).toMatch(/ItemEdit/);

    const badIconSize = VALID_OUTLOOK_XML.replace(
      '<IconUrl DefaultValue="https://useredline.dev/addin/icons/icon-64.png"/>',
      '<IconUrl DefaultValue="https://useredline.dev/addin/icons/icon-32.png"/>',
    );
    expect(validateManifestXml(badIconSize, 'custom.xml', ROOT).join('\n')).toMatch(/expected 64x64/i);

    const noRead = VALID_OUTLOOK_XML.replace('MessageReadCommandSurface', 'OtherSurface');
    expect(validateManifestXml(noRead, 'outlook-manifest.xml', ROOT).join('\n')).toMatch(/MessageReadCommandSurface/);

    const noCompose = VALID_OUTLOOK_XML.replace('MessageComposeCommandSurface', 'OtherSurface');
    expect(validateManifestXml(noCompose, 'outlook-manifest.xml', ROOT).join('\n')).toMatch(/MessageComposeCommandSurface/);
  });

  it('catches duplicate <Id> values across manifests via DOM parsing', async () => {
    const { mkdirSync } = await import('node:fs');
    const dir = mkdtempSync(join(tmpdir(), 'redline-manifests-'));
    try {
      const addinDir = join(dir, 'public', 'addin');
      mkdirSync(addinDir, { recursive: true });
      const sameIdOutlook = VALID_OUTLOOK_XML.replace(
        '4f29c810-7b64-4d8e-a132-9c5e3a71f402',
        '8a4b7d92-3c1e-4f6a-9b25-7e10c4a82d11',
      );
      writeFileSync(join(addinDir, 'word-manifest.xml'), VALID_WORD_XML, 'utf8');
      writeFileSync(join(addinDir, 'outlook-manifest.xml'), sameIdOutlook, 'utf8');

      const result = validateAllManifests(dir);
      expect(result.errors.join('\n')).toMatch(/Duplicate manifest <Id>/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
