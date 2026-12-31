(*
  小説家になろう小説ダウンローダー(SHParserによる書き直し版)

  Delphi XE2以降およびLazarus3.6以降でコンパイルが可能
  またLazarusではLinux用の実行ファイルも構築が可能

  必要なライブラリ：
    SHParser:https://github.com/minouejapan/SimpleHTMLParser
    TRegExpr:https://github.com/andgineer/TRegExpr

    ver5.99 2026/12/31  短編作品の一部がダウンロード出来なかった不具合を修正した
    ver5.98 2026/12/16  本文を取得出来なかった場合の判定方法を修正した
    ver5.97 2026/12/13  本文を取得出来なかった場合は再度ダウンロードしてダメであればエラー処理を行うようにした
    ver5.96 2026/09/20  指定したURLが無効でもテキストファイルを出力していた不具合を修正した
    ver5.95 2026/09/19  大見出しをデコードしていなかった不具合を修正した
    ver5.94 2026/09/15  本文中に<>で囲まれた語句を不要なHTMLタグとして削除していた不具合を修正した
    ver5.93 2026/08/27  ルビの後ろに半角空白が入る場合があった不具合を修正した
                        トップページから作品情報を取得出来なくなった不具合を修正した
    ver5.92 2026/08/18  SHParserの不具合(テキスト中の半角空白文字を除去していた)修正を反映した
    ver5.91 2026/06/18  ノクターン・ミッドナイトノベルズ作品の場合タイトル名にR-18マークを付与するようにした
    ver5.9  2026/04/09  HTMLのESCシーケンス文字デコードが抜けていたため追加した
    ver5.81 2026/04/03  あらすじの改行コードを削除していた不具合を修正多
    ver5.8  2026/03/22  Lazarusで構築した場合、ルビの処理が不完全になる不具合を修正した
    ver5.7  2025/12/07  タイトル名・ファイル名への進捗状況付加処理が不十分だった不具合を修正した
    ver5.6  2025/12/07  完結作品に【完結】が好かされない場合があった不具合を修正した
                        Naro2mobi/extdl_gui(2)から呼ばれた場合にファイル名に連載状況が付加されない
                        場合があった不具合を修正した
    ver5.5  2025/12/04  大見出しを認識出来なかった不具合を修正した
                        本文中の改行が余分に入ってしまう不具合を修正した
                        連載状況を付加する処理がおかしかったのを修正した
    ver5.4  2025/11/20  出力テキストの形式をkakuyomudlと同じになるように調整した
                        前書き・後書きの最後に改行コードがある場合は削除するようにした
    ver5.3  2025/11/09  連載中で60日以上更新がない作品は連載状況を【中断】になるように戻した
                        あらすじがない作品はログファイルに「あらすじ」を入れないようにした
                        ログファイルの最後に付加する日付を日付と時刻に変更した
    ver5.22 2025/11/04  Naro2mobi/Extdl_gui2に送るタイトル名に連載状況を付加していなかった不具合を修正した
    ver5.21 2025/11/03  Naro2mobiから呼ばれた場合ファイル名処理で失敗する不具合を修正した
    ver5.2  2025/11/03  保存するファイル名をフルパス指定に変更した
                        ファイルが保存されたかどうか確認するようにした
                        タイトルに"完結"が含まれている場合は【完結済】を付加しないようにした
    ver5.11 2025/11/02  Delphi対応が不完全だったためNaro2mobiにメッセージを送信出来ていなかった不具合を修正した
    ver5.1  2025/11/01  本文の改行が削除されていた不具合を修正した
                        Delphiでコンパイルできなかった不具合を修正した
    ver5.0  2025/10/30  na6dl ver5.0としてプロジェクトを更新した

    ver4.5までの更新履歴はna6dl_old.dprを参照

*)
program na6dl;

{$IFDEF FPC}
  {$MODE DELPHI}
  {$CODEPAGE UTF8}
{$ENDIF}

// DelphiとLazarusでWINDOWSの定義が違うため改めてMSWINを定義する
{$IFDEF WINDOWS}
  {$DEFINE MSWIN}
{$ENDIF}
{$IFDEF MSWINDOWS}
  {$DEFINE MSWIN}
{$ENDIF}

{$IFDEF MSWIN}
  {$APPTYPE CONSOLE}
{$ENDIF}

uses
{$IFDEF UNIX}{$IFDEF USECThreads}
  cthreads,
{$ENDIF}{$ENDIF}
  Classes,
  SysUtils,
  DateUtils,
  RegExpr,
{$IFDEF MSWIN}
  Windows,
  Messages,
{$ENDIF}
  UniHtml,
  SHParser,
{$IFDEF FPC}
  LazUTF8
{$ELSE}
  LazUTF8wrap
{$ENDIF}
  ;
(* このブロックはDelphiでプロジェクト構成を変えると中途半端に整形・削除されることがあるため要注意
   念のため削除されても復活できるようにコメントで残す
{$IFDEF FPC}
  LazUTF8
{$ELSE}
  LazUTF8wrap
{$ENDIF}
  ;
*)

{$R *.res}
{$R na6dlver.res}

type
  TNvStat = record    // 作品情報保存用
    NvlStat,          // 連載状況
    AuthURL,          // 作者URL
    FirstDt,          // 掲載日
    FinalDt,          // 最終掲載日
    LatestDt,         // 差新掲載日
    LastUpDt: string; // 最終更新日
    TotalPg: integer; // 総ページ数
  end;

const
  VERSION = 'na6dl ver5.99 2026/12/31 INOUE, masahiro';
// 改行コード
{$IFDEF LINUX}
  CRLF = #10;
{$ELSE}
  CRLF = #13#10;
{$ENDIF}
// ログファイル表題 (他のダウンローダーと統一するためCONST定義とした
  NVURL  = '小説URL   :';
  NVTITLE= 'タイトル  :';
  NVAUTH = '作者      :';
  NVAURL = '作者URL   :';
  NVBIGN = '掲載日    :';
  NVFINI = '最終掲載日:';
  NVLUPD = '最新掲載日:';
  NVLRNW = '最終更新日:';
  NVSYNP = 'あらすじ  :';

{$IFDEF MSWIN}
  // ユーザメッセージID
  WM_DLINFO  = WM_USER + 30;
  WM_DLERROR = WM_USER + 31;
{$ENDIF}
  // 中断判定日数
  INTRPTN = 60; // 日

  // R-18マーク
  R18MARK = '【R-18】';


var
  TextBuff, LogFile: TStringList;
  FileName, LogName, StartPage: string;
  CpTitle: string;
  CookieName,
  CookieData: string;
  hWnd: THandle;
  StartN: integer;
  ExtFName: boolean;


// HTML特殊文字の処理
// 1)エスケープ文字列 → 実際の文字
// 2)&#x????; → 通常の文字
function Restore2RealChar(Base: string): string;
var
  tmp, cd, rcd: string;
  w: integer;
  ch: Char;
  wch: WideChar;
  r: TRegExpr;
begin
  // エスケープされた文字
  tmp := UTF8StringReplace(Base, '&quot;',    '"',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp,  '&nbsp;',    ' ',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp,  '&yen;',     '\',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp,  '&brvbar;',  '|',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp,  '&copy;',    '©',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp,  '&amp;',     '&',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp,  '》 ',       '》', [rfReplaceAll]);
  // &#????;にエンコードされた文字をデコードする(2023/3/19)
  // 正規表現による処理に変更した(2024/3/9)
  r := TRegExpr.Create;
  try
    // HTMLエスケープ文字(&#xxxx;)
    r.Expression  := '&#\w{2,6};';
    r.InputString := tmp;
    if r.Exec then
    begin
      repeat
        UTF8Delete(tmp, r.MatchPos[0], r.MatchLen[0]);
        cd := r.Match[0];
        UTF8Delete(cd, 1, 2);           // &#を削除する
        UTF8Delete(cd, UTF8Length(cd), 1);  // 最後の;を削除する
        if cd[1] = 'x' then         // 先頭が16進数を表すxであればDelphiの16進数接頭文字$に変更する
          cd[1] := '$';
        try
          w := StrToInt(cd);
          ch := Char(w);
        except
          ch := '？';
        end;
        UTF8Insert(ch, tmp, r.MatchPos[0]);
      until not r.ExecNext;
    end;
    // unicodeエスケープ文字(\uxxxx)
    r.Expression  := '\\u[0-9A-Fa-f]{4}';
    r.InputString := tmp;
    if r.Exec then
    begin
      repeat
        cd := r.Match[0];
        rcd := '\' + cd;
        UTF8Delete(cd, 1, 2);   // \uを削除する
        UTF8Insert('$', cd, 1); // 先頭に16進数接頭文字$を追加する
        try
          w := StrToInt(cd);
          wch := Char(w);
        except
          wch := '？';
        end;
        tmp := ReplaceRegExpr(rcd, tmp, wch);
      until not r.ExecNext;
    end;
  finally
    r.Free;
  end;
  Result := tmp;
end;

// なろう系青空文庫準拠形式エンコード (TSHParserのOnBeforeGetTextから呼ばれる)
function AozoraDecord(Src: string): string;
var
  tmp: string;
begin
  // 本文中の改行は</p>で処理するため<br />があれば除去しておく
  tmp := UTF8StringReplace(Src, '<br />', '',  [rfReplaceAll]);
  // 青空文庫形式タグ文字を青空文庫形式でエスケープする
  tmp := UTF8StringReplace(tmp, '<rp>《</rp><rt>', '</rb><rp>(</rp><rt>',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp, '</rt><rp>》</rp></ruby>', '</rt><rp>)</rp></ruby>',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp, '《', '※［＃始め二重山括弧、1-1-52］',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp, '》', '※［＃終わり二重山括弧、1-1-53］',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp, '｜', '※［＃縦線、1-1-35］',   [rfReplaceAll]);
  // 青空文庫形式で保存する際のルビの変換
  tmp := UTF8StringReplace(tmp,  '<ruby><rb>', '｜', [rfReplaceAll]);
  tmp := ReplaceRegExpr('</rb><rp>.*?</rp><rt>', tmp, '《');
  tmp := ReplaceRegExpr('</rt><rp>.*?</rp></ruby>', tmp, '》');
  // 青空文庫形式で保存する際のルビの変換
  tmp := UTF8StringReplace(tmp,  '<ruby>', '｜', [rfReplaceAll]);
  tmp := ReplaceRegExpr('<rp>.*?</rp><rt>', tmp, '《');
  tmp := ReplaceRegExpr('</rt><rp>.*?</rp></ruby>', tmp, '》');
  // 埋め込み画像を変換する
  tmp := ReplaceRegExpr('<a href=".*?"><img src="', tmp, CRLF + '［＃リンクの図（');
  tmp := ReplaceRegExpr('" alt=.*?/>', tmp, '）入る］' + CRLF);
  // 埋め込みリンクを変換する
  tmp := UTF8StringReplace(tmp, '<a href="', CRLF + '［＃リンク（', [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp, '">挿絵</a>', '）入る］' + CRLF, [rfReplaceAll]);
  // 本文中の改行コードを置換する(各段落<p id="xx">段落</p>の最後の</p>を改行コードに変える)
  tmp :=  UTF8StringReplace(tmp, '</p>', CRLF, [rfReplaceAll]);
  // HTML ESCシーケンスのデコード
  tmp := Restore2RealChar(tmp);
  Result := tmp;
end;

// '&lt;'と'&gt;'を'<'と'>'に変換する
// 余分なHTMLタグを除去する前にこれらをデコードするとHTMLタグとして削除されるためテキスト変換の最後に処理する
function AfterDecord(Base: string): string;
var
  tmp: string;
begin
  tmp := UTF8StringReplace(Base, '&lt;',      '<',  [rfReplaceAll]);
  tmp := UTF8StringReplace(tmp,  '&gt;',      '>',  [rfReplaceAll]);
  Result := tmp;
end;

// 作品情報取得
function GetNvStat(Src: string): TNvStat;
var
  aurl, res, sn, tmp: string;
  pn, dd: integer;
  Parser: TSHParser;
  upd: TDateTime;
  function GetDateTimeFmt(DateStr: string): TDateTime;
  var
    tmp: string;
  begin
    tmp := DateStr;
    tmp := UTF8StringReplace(tmp, '年 ', '/', [rfReplaceAll]);
    tmp := UTF8StringReplace(tmp, '月', '/', [rfReplaceAll]);
    tmp := UTF8StringReplace(tmp, '日', '', [rfReplaceAll]);
    tmp := UTF8StringReplace(tmp, '時', ':', [rfReplaceAll]);
    tmp := UTF8StringReplace(tmp, '分', ':00', [rfReplaceAll]);
    Result := StrToDateTime(tmp);
  end;
begin
  Result.TotalPg := 0;
  Result.AuthURL := '';
  Parser := TSHParser.Create(Src);
  try                       //<a class="c-menu__item c-menu__item--headnav c-menu__item--separate" href="
    aurl := Parser.FindRegex('<a class="c-menu__item c-menu__item--head.*?" href="', '">作品情報</a>', False);
  finally
    Parser.Free;
  end;
  res := GetHTML(aurl, CookieName, CookieData);
  Parser := TSHParser.Create(res);
  try
    tmp :=  Parser.FindRegex('<span class="p-infotop-type__type.*?">', '</span>', False);
    if tmp = '完結済' then  // 完結済は完結に修正する
      tmp := '完結';
    Result.NvlStat := tmp;
    Result.AuthURL := Parser.FindRegex('<dd class="p-infotop-data__value"><a href="', '">', False);
    Result.FirstDt := Parser.FindRegex('<dt class="p-infotop-data__title">掲載日</dt>.*?">', '</dd>', False);
    Result.LatestDt := Parser.FindRegex('<dt class="p-infotop-data__title">最終掲載日</dt>.*?">', '</dd>', False);
    Result.FinalDt := Parser.FindRegex('<dt class="p-infotop-data__title">最新掲載日</dt>.*?">', '</dd>', False);
    Result.LastUpDt := Parser.FindRegex('<dt class="p-infotop-data__title">最終更新日</dt>.*?">', '</dd>', False);  // 短編のみ
{$IFDEF FPC}
    sn := SysToUTF8(Parser.Find('span', 'class', 'p-infotop-type__allep', False));
{$ELSE}
    sn := Parser.Find('span', 'class', 'p-infotop-type__allep', False);
{$ENDIF}
    // エピソード数を取得する
    sn := ReplaceRegExpr('全', ReplaceRegExpr('エピソード', sn, ''), '');
    sn := StringReplace(sn, ',', '', [rfReplaceAll]);
    if sn <> '' then
    begin
      try
        pn := StrToInt(sn);
      except
        pn := 0;
      end;
    end else
      pn := 0;
    // 連載状況が連載中であれば最新掲載日からの経過日数を取得し、INTRPTN日以上であれば連載状況を中断に変える
    if Result.NvlStat = '連載中' then
    begin
      if Result.FinalDt <> '' then
      begin
        upd := GetDateTimeFmt(Result.FinalDt);
        dd := DaysBetween(Today, upd);
        if dd > INTRPTN then
          Result.NvlStat := '中断';
      end;
    end;
  finally
    Parser.Free;
  end;
  Result.TotalPg := pn;
end;

// 章タイトルを取得する
function GetChapTitle(HTMLSrc: string): string;
var
  src, res: string;
  r: TRegExpr;
begin
  Result := '';
  // 実行環境がlINUXの場合も想定してCRLFをCRとLFそれぞれで削除する
  src := UTF8StringReplace(HTMLSrc, #13, '', [rfReplaceAll]);
  src := UTF8StringReplace(HTMLSrc, #10, '', [rfReplaceAll]);
  r := TRegExpr.Create;
  try
    r.InputString := src;
    r.Expression  := '<div class="c-announce">.*?<span>.*?</span>';
    if r.Exec then
    begin
      res := r.Match[0];
      res := ReplaceRegExpr('<div class="c-announce">.*?<span>', ReplaceRegExpr('</span>', res, ''), '');
      Result := AfterDecord(AozoraDecord(res));
    end;
  finally
    r.Free;
  end;
end;

// 各話の本文を取得する
function GetBody(HTMLSrc: string): string;
var
  Parser: TSHParser;
  txt, res, chap: string;
label
  Quit;
begin
  txt := '';
  chap := GetChapTitle(HTMLSrc);
  if chap <> '' then
  begin
    // 章タイトルがある
    if chap <> CpTitle then
    begin
      CpTitle := chap;
      txt := '［＃大見出し］' + chap + '［＃大見出し終わり］' + CRLF;
    end;
  end;
  Result := '';
  Parser := TSHParser.Create(HTMLSrc);
  try
    // テキスト化の前処理を登録する
    Parser.OnBeforeGetText := @AozoraDecord;
    Parser.OnAfterGetText  := @AfterDecord;

    res := Parser.Find('h1', 'class', 'p-novel__title p-novel__title--rensai');
    // 各話タイトルを取得出来なかった場合はResult = ''の状態で返す
    if res = '' then
      res := Parser.Find('h1', 'class', 'p-novel__title');
    if res <> '' then
      txt := txt + '［＃中見出し］' + res + '［＃中見出し終わり］'+ CRLF
    else
      Goto Quit;
		// 前書き
    res := Parser.Find('div', 'class', 'js-novel-text p-novel__text p-novel__text--preface');
    if res <> '' then
    begin
      // 最後にCRLFがついている場合は削除する
      if Copy(res, Length(res) - 1, 2) = CRLF then
        Delete(res, Length(res) - 1, 2);
      txt := txt + '［＃ここから罫囲み］' + CRLF + res + CRLF + '［＃ここで罫囲み終わり］' + CRLF + '［＃水平線］' + CRLF;
    end;
    // 本文
    res := Parser.Find('div', 'class', 'js-novel-text p-novel__text');
    txt := txt + res + CRLF;
    // 後書き
    res := Parser.Find('div', 'class', 'js-novel-text p-novel__text p-novel__text--afterword');
    if res <> '' then
    begin
      // 最後にCRLFがついている場合は削除する
      if Copy(res, Length(res) - 1, 2) = CRLF then
        Delete(res, Length(res) - 1, 2);
      txt := txt + '［＃水平線］' + CRLF + '［＃ここから罫囲み］' + CRLF + res + CRLF + '［＃ここで罫囲み終わり］' + CRLF;
    end;
    // ページ終わり
    txt := txt + '［＃改ページ］';
    Result := txt;
Quit:
  finally
    Parser.Free;
  end;
end;

// メイン処理
function NarouDL(URLAddr: string): Boolean;
var
  res, aurl, txt, title, author, st, sendstr: string;
  stat: TNvStat;
  i, rn: integer;
  Parser: TSHParser;
  r: TRegExpr;
  isShort: boolean;
{$IFDEF FPC}
  ws: WideString;
{$ENDIF}
{$IFDEF MSWIN}
  CDS: TCopyDataStruct;
  conhdl: THandle;
{$ENDIF}
label
  Retry;
begin
  Result := False;
  res := GetHTML(URLAddr, CookieName, CookieData);
  if UTF8Pos('<title>エラー</title>', res) > 1 then   // 作品がない
    Exit;
  // トップページ
  stat :=  GetNvStat(res);
  isShort := stat.NvlStat = '短編';
  st := '【' + stat.NvlStat + '】';
  Parser := TSHParser.Create(res);
  try
    // テキスト化の前処理を登録する
    Parser.OnBeforeGetText := @AozoraDecord;
    Parser.OnBeforeGetText := @AfterDecord;
    title := Parser.Find('h1', 'class', 'p-novel__title');
    if title = '' then
      Exit;
    // 作品タイトルに進捗状況を付加する
    if ((st = '【完結】') and (UTF8Pos('完結', title) = 0)) or (st <> '【完結】') then
      title    := st + title;
    // R-18マーク付与
    if CookieName <> '' then
      title := R18MARK + title;
    // ファイル名を準備する
    if FileName = '' then
    begin
      FileName := Parser.PathFilter(title);
      ExtFName := False;
      LogName  := FileName + '.log';
      FileName := FileName + '.txt';
    end else begin
      LogName := ChangeFileExt(FileName, '.log');
      ExtFName := True;
    end;

    TextBuff.Add(title);
    author := Parser.Find('div', 'class', 'p-novel__author', False);
    author := ReplaceRegExpr('<.*?>', ReplaceRegExpr('作者：', author, ''), '');
    TextBuff.Add(author);
    TextBuff.Add(CRLF + '［＃改ページ］');
    // あらすじは<br />で改行なのでテキスト成型なしで取得
    txt := Parser.Find('div', 'class', 'p-novel__summary', False);
    if txt <> '' then
    begin
      txt := ReplaceRegExpr('(<br />|<br>)', txt, CRLF);
      txt := AozoraDecord(txt);
      TextBuff.Add('［＃ここから罫囲み］' + CRLF + txt + CRLF + '［＃ここで罫囲み終わり］' + CRLF + '［＃改ページ］')
		end; // else TextBuff.Add('［＃改ページ］');
    LogFile.Add(NVURL + URLAddr);
    LogFile.Add(NVTITLE + title);
    LogFile.Add(NVAUTH + author);
    LogFile.Add(NVAURL + stat.AuthURL);
    LogFile.Add(NVBIGN + stat.FirstDt);
    if stat.LatestDt <> '' then
      LogFile.Add(NVFINI + stat.LatestDt)
    else if stat.FinalDt <> '' then
      LogFile.Add(NVLUPD + stat.FinalDt)
    else if stat.LastUpDt <> '' then
      LogFile.Add(NVLRNW + stat.LastUpDt);
    if txt <> '' then
      LogFile.Add(NVSYNP);
    LogFile.Add(txt + CRLF);
    LogFile.Add(DateTimeToStr(Now));
{$IFDEF MSWIN}
    // Naro2mobiから呼び出された場合は進捗状況をSendする
    if hWnd <> 0 then
    begin
      conhdl := GetStdHandle(STD_OUTPUT_HANDLE);
      sendstr := title + ',' + author;
      Cds.dwData := Stat.TotalPg - StartN + 1;
    {$IFDEF FPC}
      ws := UTF8ToUTF16(sendstr);
      Cds.cbData := ByteLength(ws) + 2;
      Cds.lpData := PWideChar(ws);
    {$ELSE}
      Cds.cbData := (UTF8Length(sendstr) + 1) * SizeOf(Char);
      Cds.lpData := Pointer(sendstr);
    {$ENDIF}
      SendMessage(hWnd, WM_COPYDATA, conhdl, LPARAM(Addr(Cds)));
    end;
{$ENDIF}
  finally
    Parser.Free;
  end;
  // 短編の処理
  if isShort then
  begin
    r := TRegExpr.Create;
    try
      r.InputString := res;
      r.Expression  := '<article class="p-novel">.*?</article>';
      if r.Exec then
        res := GetBody(r.Match[0]);
    finally
      r.Free;
    end;
    //TextBuff.Add('［＃中見出し］' + title + '［＃中見出し終わり］');
    TextBuff.Add(res);
    Writeln('短編のエピソードを取得しました.');
    Result := True;
    Exit;
  end;
  Writeln('全' + IntToStr(stat.TotalPg) + 'ページ');
  Write('各話を取得中 [  0/' + Format('%3d', [stat.TotalPg]) + ']');
  CpTitle := '';  // 章タイトル検出用
  // 各話を取得する
  for i := StartN to stat.TotalPg do
  begin
    Write(#13'各話を取得中 [' + Format('%3d', [i]) + '/' + Format('%3d', [stat.TotalPg]) +']');
    aurl := URLAddr + IntToStr(i) + '/';
    rn := 0;
Retry:
    res := GetHTML(aurl, CookieName, CookieData);
    r := TRegExpr.Create;
    try
      r.InputString := res;
      r.Expression  := '<div class="c-announce">.*?</article>';
      if r.Exec then
        res := r.Match[0];
    finally
      r.Free;
    end;
    txt := GetBody(res); // 本文を取得する
    // 本文を取得出来なかった場合は再度ダウンロードを試みてダメな場合はエラー処理を行う
    if txt = '' then
    begin
      Inc(rn);
      if rn < 3 then
      begin
        Sleep(1000);
        Goto Retry;
			end else begin
        SendMessage(hWNd, WM_DLERROR, i - StartN + 1, 0);
        TextBuff.Add('＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝');
        TextBuff.Add('＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝');
        TextBuff.Add('ページNo.' +IntToStr(i - StartN + 1) + ' をダウンロード出来ませんでした');
        TextBuff.Add('＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝');
        TextBuff.Add('＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝');
      end;
		end else
		  TextBuff.Add(txt);
{$IFDEF MSWIN}
    if hWnd <> 0 then
      SendMessage(hWnd, WM_DLINFO, i - StartN + 1, 1);
{$ENDIF}
    Sleep(500); // サーバー側に負荷をかけないよう0.5秒のインターバルを入れる
  end;
  Writeln(CRLF+ ' ... ' + IntToStr(stat.TotalPg) + ' 個のエピソードを取得しました.');
  Result := True;
end;

var
  aurl, op, path, fn, ln: string;
  i: integer;


begin
  if ParamCount = 0 then
  begin
    Writeln('');
    Writeln(VERSION);
    Writeln('  使用方法');
    Writeln('  na6dl [-sDL開始ページ番号] 小説トップページURL [保存するファイル名(省略するとタイトル名で保存します)]');
    ExitCode := -1;
    Exit;
  end;
  StartN := 1;
  ExitCode := 0;
  // オプション引数取得
  for i := 0 to ParamCount - 1 do
  begin
    op := ParamStr(i + 1);
    // Naro2mobiのWindowsハンドル
    if UTF8Pos('-h', op) = 1 then
    begin
      UTF8Delete(op, 1, 2);
      try
        hWnd := StrToInt(op);
      except
        Writeln('Error: Invalid Naro2mobi Handle.');
        ExitCode := -1;
        Exit;
      end;
    // DL開始ページ番号
    end else if UTF8Pos('-s', op) = 1 then
    begin
      UTF8Delete(op, 1, 2);
      StartPage := op;
      try
        StartN := StrToInt(op);
      except
        Writeln('Error: Invalid Start Page Number.');
        ExitCode := -1;
        Exit;
      end;
    // 作品URL
    end else if UTF8Pos('https:', op) = 1 then
    begin
      aurl := op;
      if UTF8Copy(aurl, UTF8Length(aurl), 1) <> '/' then
        aurl := aurl + '/';
    // それ以外であれば保存ファイル名
    end else begin
      FileName := op;
      if UTF8UpperCase(ExtractFileExt(op)) <> '.TXT' then
        FileName := FileName + '.txt';
    end;
  end;

  if (UTF8Pos('https://ncode.syosetu.com/n', aurl) <> 1) and (UTF8Pos('https://novel18.syosetu.com/n', aurl) <> 1) then
  begin
    Writeln('小説のURLが違います.');
    ExitCode := -1;
    Exit;
  end;
  // ノクターン系かどうか
  CookieName := ''; CookieData := '';
  if UTF8Pos('https://novel18.syosetu.com/n', aurl) = 1 then
  begin
    CookieName := 'over18';
    CookieData := 'yes';
  end;

  TextBuff := TStringList.Create;
  LogFile  := TStringList.Create;
  try
    Write('小説情報を取得中 ' + aurl + ' ... ');
    if NarouDL(aurl) then
    begin
      if not ExtFName then
      begin
        path := ExtractFilePath(ParamStr(0));
        fn   := path + FileName;
        ln   := path + LogName;
      end else begin
        fn   := FileName;
        ln   := LogName;
      end;
      TextBuff.SaveToFile(fn, TEncoding.UTF8);
      LogFile.SaveToFile(ln, TEncoding.UTF8);
      if not FileExists(fn) then
        Writeln(fn + 'の保存に失敗しました.')
      else
        Writeln(FileName + 'を保存しました.');
      Writeln('終了しました.');
		end else
      Writeln('指定URLの作品を取得出来ませんでした.');
	finally
    TextBuff.Free;
    LogFile.Free;
  end;
end.

