// Build the publishable add-in into ../dist, with the manifest pointing at BASE_URL.
// Usage: node build.mjs https://example.github.io/project-control-hub
import { cpSync, mkdirSync, rmSync, writeFileSync, readFileSync, existsSync } from "node:fs";
import { randomUUID } from "node:crypto";

const base = (process.argv[2] || "https://localhost:3000").replace(/\/+$/, "");
const root = new URL("..", import.meta.url).pathname;
const idFile = `${root}tools/addin-id.txt`;
if (!existsSync(idFile)) writeFileSync(idFile, randomUUID());
const id = readFileSync(idFile, "utf8").trim();
const version = JSON.parse(readFileSync(`${root}tools/version.json`, "utf8")).version;

rmSync(`${root}dist`, { recursive: true, force: true });
mkdirSync(`${root}dist`, { recursive: true });
cpSync(`${root}src`, `${root}dist`, { recursive: true });
writeFileSync(`${root}dist/.nojekyll`, "");

// Give every release fresh file addresses so Outlook does not keep running a cached copy.
import { readdirSync } from "node:fs";
const stamp = Date.now().toString(36);
const bust = (file, fn) => writeFileSync(file, fn(readFileSync(file, "utf8")));
writeFileSync(`${root}dist/version.json`, JSON.stringify({ build: stamp, version, builtAt: new Date().toISOString() }));
for (const f of readdirSync(`${root}dist/js`)) {
  bust(`${root}dist/js/${f}`, (t) => t.replace(/(from\s+"\.\/[\w-]+\.js)"/g, `$1?b=${stamp}"`).replace(/(import\("\.\.\/vendor\/[\w.-]+\.mjs)"/g, `$1?b=${stamp}"`));
}

const x = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");

function overrides(v11) {
  return `
      <Requirements>
        <bt:Sets DefaultMinVersion="1.5">
          <bt:Set Name="Mailbox"/>
        </bt:Sets>
      </Requirements>
      <Hosts>
        <Host xsi:type="MailHost">
          <DesktopFormFactor>
            <FunctionFile resid="Commands.Url"/>
            <ExtensionPoint xsi:type="MessageReadCommandSurface">
              <OfficeTab id="TabDefault">
                <Group id="pchReadGroup">
                  <Label resid="GroupLabel"/>
                  <Control xsi:type="Button" id="pchOpenPane">
                    <Label resid="PaneButton.Label"/>
                    <Supertip>
                      <Title resid="PaneButton.Label"/>
                      <Description resid="PaneButton.Tooltip"/>
                    </Supertip>
                    <Icon>
                      <bt:Image size="16" resid="Icon.16"/>
                      <bt:Image size="32" resid="Icon.32"/>
                      <bt:Image size="80" resid="Icon.80"/>
                    </Icon>
                    <Action xsi:type="ShowTaskpane">
                      <SourceLocation resid="Taskpane.Url"/>${v11 ? "\n                      <SupportsPinning>true</SupportsPinning>" : ""}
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
          <bt:Image id="Icon.16" DefaultValue="${base}/assets/icon-16.png"/>
          <bt:Image id="Icon.32" DefaultValue="${base}/assets/icon-32.png"/>
          <bt:Image id="Icon.80" DefaultValue="${base}/assets/icon-80.png"/>
        </bt:Images>
        <bt:Urls>
          <bt:Url id="Commands.Url" DefaultValue="${base}/commands.html"/>
          <bt:Url id="Taskpane.Url" DefaultValue="${base}/taskpane.html?v=${version}"/>
        </bt:Urls>
        <bt:ShortStrings>
          <bt:String id="GroupLabel" DefaultValue="Project Control Hub"/>
          <bt:String id="PaneButton.Label" DefaultValue="Contract check"/>
        </bt:ShortStrings>
        <bt:LongStrings>
          <bt:String id="PaneButton.Tooltip" DefaultValue="Assess this email against the project's contracts: clocks, deadlines and an outline view of the merits."/>
        </bt:LongStrings>
      </Resources>`;
}

const manifest = `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:mailappor="http://schemas.microsoft.com/office/mailappversionoverrides/1.0"
           xsi:type="MailApp">
  <Id>${id}</Id>
  <Version>${version}</Version>
  <ProviderName>Project Control Hub</ProviderName>
  <DefaultLocale>en-GB</DefaultLocale>
  <DisplayName DefaultValue="Project Control Hub"/>
  <Description DefaultValue="${x("Checks construction project emails against the contracts: which contract, which clock, the deadline and an outline view of the merits. Test version.")}"/>
  <IconUrl DefaultValue="${base}/assets/icon-64.png"/>
  <HighResolutionIconUrl DefaultValue="${base}/assets/icon-128.png"/>
  <SupportUrl DefaultValue="${base}/support.html"/>
  <AppDomains>
    <AppDomain>${base.replace(/^(https:\/\/[^/]+).*$/, "$1")}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Mailbox"/>
  </Hosts>
  <Requirements>
    <Sets>
      <Set Name="Mailbox" MinVersion="1.5"/>
    </Sets>
  </Requirements>
  <FormSettings>
    <Form xsi:type="ItemRead">
      <DesktopSettings>
        <SourceLocation DefaultValue="${base}/taskpane.html?v=${version}"/>
        <RequestedHeight>250</RequestedHeight>
      </DesktopSettings>
    </Form>
  </FormSettings>
  <Permissions>ReadWriteMailbox</Permissions>
  <Rule xsi:type="RuleCollection" Mode="Or">
    <Rule xsi:type="ItemIs" ItemType="Message" FormType="Read"/>
  </Rule>
  <DisableEntityHighlighting>false</DisableEntityHighlighting>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides" xsi:type="VersionOverridesV1_0">${overrides(false)}
    <VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides/1.1" xsi:type="VersionOverridesV1_1">${overrides(true)}
    </VersionOverrides>
  </VersionOverrides>
</OfficeApp>
`;
writeFileSync(`${root}dist/manifest.xml`, manifest);
console.log(`Built dist/ for ${base} (add-in id ${id}, version ${version})`);
