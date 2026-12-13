---
jupytext:
  text_representation:
    extension: .md
    format_name: myst
    format_version: 0.13
kernelspec:
  display_name: Python 3
  language: python
  name: python3
title: Sandbox
abstract: ""
authors:
  - name: Charlih Chen
exports:
  - format: typst
    template: lapreprint-typst
    output: _build/exports/typst/
---

# Sandbox

---

## Top menu

All | Search | Images | Videos | Maps | News | Shopping | More

Home | About | Blog | Contact | Product | Search

Home | A-Z | Blog | Sandbox | Search | More...

## In between

As separate bar / line / divider : Do the similar as Time square news, newest blog, or stock ticker scrolling display between Top menu and below main content page.

## World Language

Kept here for future use: [World Language](../pages/part01/world_language.md)

[language](language/language.html)

## Chinese character

https://indexbox.com/chinese/Chinese.md

- [URL1](chinese/ChineseCharacter.html)
- [URL2](chinese/ChineseCharacter.md)
''' # Chinese Character '''
- https://indexbox.com/chinese/ChineseCharacter.html
- https://indexbox.com/chinese/character.html

## test1

https://github.com/MonloHua/geng-skill

https://github.com/woaibujian/gengku

https://uptogo.com.tw/文化/最近有什麼流行用語？/

## test2

- https://indexbox.com/indexdatabase/sandbox/sandbox.md
- ../indexdatabase/sandbox/sandbox.md
- https://github.com/charlih4index/indexdatabase/sandbox/sandbox.md
- https://github.com/charlih4index/indexdatabase/blob/main/sandbox/sandbox.md

### 美股熱門ETF排行榜

| 股票代號 | 股票名稱 | 2026/10/6 收盤價 | 報酬率:月至今 | 報酬率:季至今 | 報酬率:年至今 |
|---------|---------|------------------|--------------|---------------|--------------|
| VOO | Vanguard標普500 ETF | 716.20 | 2.19% | 2.19% | 14.20% |
| QQQ | Invesco那斯達克100 ETF | 759.66 | 2.69% | 2.69% | 23.66% |
| VT | Vanguard 全球股票ETF | 160.70 | 1.81% | 1.81% | 13.92% |
| VTI | Vanguard全美股市ETF | 382.54 | 2.22% | 2.22% | 14.10% | 
| QQQM | Invesco那斯達克100 ETF | 312.76 | 2.67% | 2.67% | 23.66% |
| SPY | SPDR標普500 ETF | 779.09 | 2.16% | 2.16% | 14.25% | 
| SMH | VanEck半導體ETF | 632.50 | 3.86% | 3.86% | 75.63% | 
| SOXX | iShares半導體ETF | 589.45 | 3.66% | 3.66% | 95.73% |

## test3

```
Help me to update the uploaded Excel file named "SingleWord.xlsx" on Github.com/charlih4index/indexbox/Chinese/ to extract column V labeled "釋義" content's "[名],[代],[形],[動],[副],[介],[連],[感],[助],[綴],[擬], or [量]" into column O labeled "詞類 (word class)" and insert a new whole row below the checked row. So, if column V labeled "釋義" content has 3 sections  "[名], [形], or [副]", then the Excel will insert 3 new rows then. Stay untouched, and new rows added below. And the new row's column V labeled "釋義" content to just keep its [] .... and delete all others' []..... For example, if found [名] sentence here, then remove all other [] likes [形] sentence here [動]sentence here etc.
```

Paste this into Excel → VBA → Module:

```
Sub ExtractWordClasses_InsertRows()

    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Dim text As String
    Dim classes As Variant
    Dim c As Variant
    Dim count As Long
    Dim i As Long
    Dim foundClasses As Collection
    Dim sectionText As String
    Dim startPos As Long, endPos As Long
    
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "V").End(xlUp).Row
    
    ' Word class tags to detect
    classes = Array("[名]", "[代]", "[形]", "[動]", "[副]", "[介]", "[連]", "[感]", "[擬]")
    
    ' Process bottom → top
    For r = lastRow To 2 Step -1
        
        text = ws.Cells(r, "V").Value
        
        Set foundClasses = New Collection
        
        ' Find all tags present in column V
        For Each c In classes
            If InStr(text, c) > 0 Then
                foundClasses.Add c
            End If
        Next c
        
        count = foundClasses.Count
        
        If count > 0 Then
            
            ' Insert N new rows below original row
            ws.Rows(r + 1).Resize(count).Insert Shift:=xlDown
            
            ' For each tag found, create a new row
            For i = 1 To count
                
                ' Copy entire row (A to V)
                ws.Range(ws.Cells(r, 1), ws.Cells(r, 22)).Copy _
                    Destination:=ws.Range(ws.Cells(r + i, 1), ws.Cells(r + i, 22))
                
                ' Write the word class into column O
                ws.Cells(r + i, "O").Value = foundClasses(i)
                
                ' Extract only the section belonging to this tag
                startPos = InStr(text, foundClasses(i))
                
                If startPos > 0 Then
                    ' Find next "[" after this tag
                    endPos = InStr(startPos + 1, text, "[")
                    
                    If endPos = 0 Then
                        ' No more sections → take until end of text
                        sectionText = Mid(text, startPos)
                    Else
                        ' Extract only this section
                        sectionText = Mid(text, startPos, endPos - startPos)
                    End If
                End If
                
                ' Write cleaned definition into column V
                ws.Cells(r + i, "V").Value = Trim(sectionText)
                
            Next i
            
        End If
        
    Next r

End Sub
```

```
Zhuyin0
=LEFT(I2, 1)

Zhuyin1
=MID(I2, 2, 1)

Zhuyin2
=MID(I2, 3, 1)

Zhuyin3
=MID(I2, 4, 1)

Zhuyin4
=MID(I2, 5, 1)
```

### Ridesharing

| Company | URL | Logo | App | others | Born |
|---------|-----|------|-----|--------|------|
| Uber | | | | | March 2009 |
| Lyft | | | | | June 9, 2012 |
| DiDi |  | | | DiDi Chuxing | June 2012 |
| Grab | | | | | June 2012 |
| Bolt | | | | formerly Taxify | |
| inDrive | | | | | |
| Gojek | | | | | |
| Cabify | | | | | |
| Ziro | | | | | |
| Via | | | | | |
| Gett | | | | | |
| Ztrip | | | | | |
| Arro | | | | | |
| Flywheel | | | | | |
| Wingz | | | | | |
| Hitch | | | | | |
| Curb | | | | | |
| BlaBla Car | | | | | |
| Ola | | | | | | |
| GoKid | | | | | |
| Scoop |  | | | | |

https://ride.guru/content/resources/rideshares-worldwide

### Food Delivery

| Company | URL | Logo | App | others | 
|---------|-----|------|-----|--------|
| Uber Eats | https://www.ubereats.com/ | | | |
| DoorDash | https://www.doordash.com/ | | | |
| Foodpanda | http://foodpanda.com/ | | |
| GrabFood | http://grab.com/ | | |
| Just Eat Takeaway | https://www.justeattakeaway.com/ | | |
| Meituan | https://about.meituan.com/en | | | 美團 |
| ELEME | https://www.ele.me/ | | |
| Deliveroo | https://corporate.deliveroo.co.uk/ | | |
| Delivery Hero | https://www.deliveryhero.com/ | | |
| Zomato | https://zomato.com/ | | |
| Swiggy | https://swiggy.com/ | | |
| iFood | https://www.ifood.com.br/ | | |
| Rappi | http://about.rappi.com/ | | |

## idea1

## MD syntax for Trademark and Copyright

You can use html in Markdown:

    Trademark: &trade;
    Copyright: &copy;

The Markdown-specific versions are:

    Trademark: :tm:
    Copyright: :copyright:


## stand4

### stand4 AKA. stand for AKA. 梗

梗 AKA. 哏

#### 英文梗 aka. meme name

Stand4 university <=> [Standford university](https://www.stanford.edu/).

TL;DR stands for Too Long; Didn't Read

LMAO stands for Laughing My Ass Off

BRB stands for Be Right Back

BFF stands for Best Friends Forever

LOL stands for Laughing Out Loud

Me after one email

Great. Another meeting.

LOWERCASE, GUY.



##### [簡稱](https://dictionary.cambridge.org/dictionary/chinese-traditional-english/簡稱) (Addreviation or Contraction)
- AKA <=> A.K.A. <=> a.k.a. <-> As Known As <=> Also Known As
- BGM stands for Background music (背景音樂)
- 3Q aka. Thank you
- dddd <=> 懂的都懂

#### 中文梗

##### 梗文

[丼煲處](https://www.instagram.com/donbaocanteen/) aka. [動保處](https://www.ahiqo.ntpc.gov.tw/)

https://arielhsu.tw/easy-to-remember-name/

##### 梗圖

[台灣最新梗圖](https://www.reddit.com/search/?q=%E5%8F%B0%E7%81%A3%E6%9C%80%E6%96%B0%E6%A2%97%E5%9C%96&cId=6b8b11db-2b59-4758-9c22-fd740839f417&iId=2be61c13-9b76-4dbd-9edc-77cef47488bb)

Source: [梗圖倉庫](https://memes.tw/)

![洋遇騙](https://megapx-assets.dcard.tw/images/93b7243d-275a-4f8c-9661-7abbf609e921/1280.webp)

- https://megapx-assets.dcard.tw/images/a4b2d4e8-ed20-48b7-95f4-d0b148a2a99f/1280.webp
- https://today-obs.line-scdn.net/0h6C3QeUEEaWwOKHrz564WOzZ-ZR09TnNlLE8nXyooPgtwBH47MBk6D3wrZUBzG305LkxzCnsoZV0mTS5pNQ/w1200 (沒大沒小)
- https://today-obs.line-scdn.net/0hn_Mt-zNMMXBwDSLvmYtOJ0hbPQFDayt5Ump9FVFeaBAPIXUuHG1iE11aaFxVNSJyUDkqQ1MJaBBZaHYhSA/w1200 (抬鐘人 aka. 台中人)
- https://arielhsu.tw/wp-content/uploads/2026/08/wp-1713098036224.jpg (捷運富境 aka. 捷運附近)
- https://arielhsu.tw/wp-content/uploads/2026/08/FB_IMG_1715104836983.jpg (餐烤蔬 aka.參考書)
- https://arielhsu.tw/wp-content/uploads/2026/08/wp-1713098036810.jpg (大家住易 aka.大家注意)
- https://arielhsu.tw/wp-content/uploads/2026/08/20240623_1201556409497773886560442.jpg (絲髪院 aka. 司法院)
- https://arielhsu.tw/wp-content/uploads/2026/08/20240504_055046.jpg (粥潤發 aka. 周潤發)
- https://x.com/Alldaymakememe/status/1915198951235702791/photo/1 (I'm so gay aka. 鹽酥雞 in 台語)
<img alt="image" src="https://github.com/user-attachments/assets/b9b5b802-a9f9-46bc-b18d-463db958106c" />

- https://s.yimg.com/lo/mysterio/api/c5e54c630b57d20f7ce4a9a7d15c9f52a6bade8ddc1a0b2165dd3e16eb7377fc/lightyear_networkapi/resizefill_w960%3Bquality_80%3Bformat_webp/https%3A%2F%2Fmedia.zenfs.com%2Fzh-tw%2Fftvn.com.tw%2Fc35f863d63a0fcc7ac24571bcfad08f0 (全家對麵)

##### 諧音梗

https://www.dcard.tw/topics/諧音梗

蝦味先 aka. 呷每鮮 in 台語(吃不膩)

#### Others

Here is the sampler html code to update:

From:
```
      ㄇ
      <br/>
      ㄧ
      <br/>
      ㄝ
      <br/>
      ˊ
```
To:
```
   <a href="␢ㄇㄧㄝˊ.md" target="_blank">ㄅ
      <div>
      ㄧ
      <div>
      ㄝ
      <div>
      ˊ</a>
```
## KTV

### Index by

1. 原聲原影
2. 非原聲原影

* Language
  + 國語
  + 台語
  + 客語
  + 原住民語
  + 粵語
  - 英語
  * 日語
  * 韓語

* Category1
  * 男歌手 or 男歌星
  * 女歌手 or 女歌星
  * 團 or 團體
    * 外國男歌手 or 外國男歌星 or 外國男
    * 外國女歌手 or 外國女歌星 or 外國女
    * 外國團 or 外國團體
  * 合唱

* Category2 : Favorite
  * 卡通歌曲
  * 原唱對翻唱
  * 古典音樂改編
  * 國語精選
  * 團體大合唱
  * 婚禮歌曲
  * 教會歌曲
  * 校園民歌
  * 歌唱比賽
  * 畢業歌曲
  * 組曲
  * 翻譯歌曲
  * 電影主題曲
  * 嗨歌
  * 生日歌曲
  * DIY KTV
  * 李宗盛
  * 羅大佑
  * 十一郎
  * 雨
  * 過新年
  * 美女泳裝版
  * DJ版
  * DIY字幕
  * 貓
  * 狗
  * 魚
  * AI
  * RIP (Deceased or passed away 逝世 singer) 逝世歌手列表
    * 鄧麗君 (鄧麗筠)
    * 潘安邦
    * 馬兆駿
    * 鳳飛飛 (林秋鸞)
    * 陶大偉 (陶鴻翔)
    * 李玟 (李美林)
    * 李立崴
    * 李泰祥
    * 林良樂
    * 林晏如
    * 龍劭華 (陳坤倉)
    * 高凌風 (葛元誠)
    * 郭金發
    * 柯受良
    * 黃大城
    * 黃鴻升 / 小鬼
    * 洪一峰 (洪文路)
    * 賀一航 (曾新民)
    * 江明學
    * 千百惠 (鍾蘭蕊)
    * 薛岳
    * 張雨生
    * 鄭華娟
    * 豬哥亮 (謝新達)
    * 陳艾玲 / 芝蔴
    * 陳一郎 (陳銘農)
    * 沈雁 (周美麟)
    * 蔡藍欽
    * 孫越 (孫鉞)
    * 王默君
    * 萬沙浪 (王忠義)
    * 于楓 (張豫汶)
    * 阿桑 (黃嬿璘)

台灣歌手列表: https://zh.wikipedia.org/wiki/台灣歌手列表


