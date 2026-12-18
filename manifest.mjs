export const ID='52b26058-0419-4dba-85c9-f5985b884422';
export const VERSION='1.0.1.0';
export const CLICK_TEST_ID='3e66ff70-98b5-4b86-ab0f-ba5df3a6e0d7';
export function normalizeBase(value){
  const url=new URL(String(value).trim());
  if(url.protocol!=='https:'||url.username||url.password||url.search||url.hash)
    throw Error('HTTPSで公開したフォルダのURLを指定してください（クエリやハッシュは不要です）。');
  if(!url.pathname.endsWith('/'))url.pathname+='/';
  return url.href;
}
const xml=x=>String(x).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
export function generateManifest(value,kind='player'){
  const diagnostic=kind==='click-test';
  if(!diagnostic&&kind!=='player')throw Error('不明な登録種別');
  const base=normalizeBase(value);
  const u=name=>xml(new URL(name,base).href);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xsi:type="ContentApp">
  <Id>${diagnostic?CLICK_TEST_ID:ID}</Id>
  <Version>${diagnostic?'1.0.0.0':VERSION}</Version>
  <ProviderName>Lecture Video Player</ProviderName>
  <DefaultLocale>ja-JP</DefaultLocale>
  <DisplayName DefaultValue="${diagnostic?'Lecture Video Player - Click Test':'Lecture Video Player'}"/>
  <Description DefaultValue="${diagnostic?'発表者ツールのクリック入力診断':'YouTube動画と翻訳字幕の同期再生'}"/>
  <IconUrl DefaultValue="${u('icon.png')}"/>
  <HighResolutionIconUrl DefaultValue="${u('icon-64.png')}"/>
  <SupportUrl DefaultValue="${u('setup.html')}"/>
  <Hosts><Host Name="Presentation"/></Hosts>
  <DefaultSettings>
    <SourceLocation DefaultValue="${u(diagnostic?'click-test.html':'index.html')}"/>
    <RequestedWidth>900</RequestedWidth>
    <RequestedHeight>650</RequestedHeight>
  </DefaultSettings>
  <Permissions>Restricted</Permissions>
  <AllowSnapshot>false</AllowSnapshot>
</OfficeApp>
`;
}
