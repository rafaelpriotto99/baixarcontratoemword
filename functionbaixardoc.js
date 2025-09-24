function baixarDoc(nome, sobrenome, RG, CPF, empresa, estado, data, matricula) {    
    const html = `
        <html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns:m="http://schemas.microsoft.com/office/2004/12/omml" xmlns="http://www.w3.org/TR/REC-html40"><head>
        <meta http-equiv="Content-Type" content="text/html; charset=utf-8">
        <meta name="ProgId" content="Word.Document">
        <meta name="Generator" content="Microsoft Word 15">
        <meta name="Originator" content="Microsoft Word 15">
        <link rel="File-List" href="TERMO%20DE%20ENTREGA%20E%20USO%20DE%20EQUIPAMENTO%20MÓVEL%20CORPORATIVO_arquivos/filelist.xml">
        <link rel="Edit-Time-Data" href="TERMO%20DE%20ENTREGA%20E%20USO%20DE%20EQUIPAMENTO%20MÓVEL%20CORPORATIVO_arquivos/editdata.mso">
        <!--[if !mso]>
        <style>
        v\:* {behavior:url(#default#VML);}
        o\:* {behavior:url(#default#VML);}
        w\:* {behavior:url(#default#VML);}
        .shape {behavior:url(#default#VML);}
        </style>
        <![endif]-->
        <link rel="themeData" href="TERMO%20DE%20ENTREGA%20E%20USO%20DE%20EQUIPAMENTO%20MÓVEL%20CORPORATIVO_arquivos/themedata.thmx">
        <link rel="colorSchemeMapping" href="TERMO%20DE%20ENTREGA%20E%20USO%20DE%20EQUIPAMENTO%20MÓVEL%20CORPORATIVO_arquivos/colorschememapping.xml">
        <!--[if gte mso 9]><xml>
        <w:WordDocument>
        <w:View>Print</w:View>
        <w:SpellingState>Clean</w:SpellingState>
        <w:GrammarState>Clean</w:GrammarState>
        <w:TrackMoves>false</w:TrackMoves>
        <w:TrackFormatting/>
        <w:HyphenationZone>21</w:HyphenationZone>
        <w:ValidateAgainstSchemas/>
        <w:SaveIfXMLInvalid>false</w:SaveIfXMLInvalid>
        <w:IgnoreMixedContent>false</w:IgnoreMixedContent>
        <w:AlwaysShowPlaceholderText>false</w:AlwaysShowPlaceholderText>
        <w:DoNotPromoteQF/>
        <w:LidThemeOther>PT-BR</w:LidThemeOther>
        <w:LidThemeAsian>X-NONE</w:LidThemeAsian>
        <w:LidThemeComplexScript>X-NONE</w:LidThemeComplexScript>
        <w:Compatibility>
        <w:BreakWrappedTables/>
        <w:SplitPgBreakAndParaMark/>
        </w:Compatibility>
        <w:BrowserLevel>MicrosoftInternetExplorer4</w:BrowserLevel>
        <m:mathPr>
        <m:mathFont m:val="Cambria Math"/>
        <m:brkBin m:val="before"/>
        <m:brkBinSub m:val="&#45;-"/>
        <m:smallFrac m:val="off"/>
        <m:dispDef/>
        <m:lMargin m:val="0"/>
        <m:rMargin m:val="0"/>
        <m:defJc m:val="centerGroup"/>
        <m:wrapIndent m:val="1440"/>
        <m:intLim m:val="subSup"/>
        <m:naryLim m:val="undOvr"/>
        </m:mathPr></w:WordDocument>
        </xml><![endif]--><!--[if gte mso 9]><xml>
        <w:LatentStyles DefLockedState="false" DefUnhideWhenUsed="false"
        DefSemiHidden="false" DefQFormat="false" DefPriority="99"
        LatentStyleCount="376">
        <w:LsdException Locked="false" Priority="0" QFormat="true" Name="Normal"/>
        <w:LsdException Locked="false" Priority="9" QFormat="true" Name="heading 1"/>
        <w:LsdException Locked="false" Priority="9" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="heading 2"/>
        <w:LsdException Locked="false" Priority="9" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="heading 3"/>
        <w:LsdException Locked="false" Priority="9" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="heading 4"/>
        <w:LsdException Locked="false" Priority="9" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="heading 5"/>
        <w:LsdException Locked="false" Priority="9" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="heading 6"/>
        <w:LsdException Locked="false" Priority="9" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="heading 7"/>
        <w:LsdException Locked="false" Priority="9" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="heading 8"/>
        <w:LsdException Locked="false" Priority="9" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="heading 9"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 5"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 6"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 7"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 8"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index 9"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 1"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 2"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 3"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 4"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 5"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 6"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 7"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 8"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" Name="toc 9"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Normal Indent"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="footnote text"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="annotation text"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="header"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="footer"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="index heading"/>
        <w:LsdException Locked="false" Priority="35" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="caption"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="table of figures"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="envelope address"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="envelope return"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="footnote reference"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="annotation reference"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="line number"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="page number"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="endnote reference"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="endnote text"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="table of authorities"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="macro"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="toa heading"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Bullet"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Number"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List 5"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Bullet 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Bullet 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Bullet 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Bullet 5"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Number 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Number 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Number 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Number 5"/>
        <w:LsdException Locked="false" Priority="10" QFormat="true" Name="Title"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Closing"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Signature"/>
        <w:LsdException Locked="false" Priority="1" SemiHidden="true"
        UnhideWhenUsed="true" Name="Default Paragraph Font"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Body Text"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Body Text Indent"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Continue"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Continue 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Continue 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Continue 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="List Continue 5"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Message Header"/>
        <w:LsdException Locked="false" Priority="11" QFormat="true" Name="Subtitle"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Salutation"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Date"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Body Text First Indent"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Body Text First Indent 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Note Heading"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Body Text 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Body Text 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Body Text Indent 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Body Text Indent 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Block Text"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Hyperlink"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="FollowedHyperlink"/>
        <w:LsdException Locked="false" Priority="22" QFormat="true" Name="Strong"/>
        <w:LsdException Locked="false" Priority="20" QFormat="true" Name="Emphasis"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Document Map"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Plain Text"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="E-mail Signature"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Top of Form"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Bottom of Form"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Normal (Web)"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Acronym"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Address"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Cite"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Code"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Definition"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Keyboard"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Preformatted"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Sample"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Typewriter"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="HTML Variable"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Normal Table"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="annotation subject"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="No List"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Outline List 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Outline List 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Outline List 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Simple 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Simple 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Simple 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Classic 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Classic 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Classic 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Classic 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Colorful 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Colorful 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Colorful 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Columns 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Columns 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Columns 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Columns 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Columns 5"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Grid 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Grid 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Grid 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Grid 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Grid 5"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Grid 6"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Grid 7"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Grid 8"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table List 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table List 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table List 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table List 4"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table List 5"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table List 6"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table List 7"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table List 8"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table 3D effects 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table 3D effects 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table 3D effects 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Contemporary"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Elegant"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Professional"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Subtle 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Subtle 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Web 1"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Web 2"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Web 3"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Balloon Text"/>
        <w:LsdException Locked="false" Priority="39" Name="Table Grid"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Table Theme"/>
        <w:LsdException Locked="false" SemiHidden="true" Name="Placeholder Text"/>
        <w:LsdException Locked="false" Priority="1" QFormat="true" Name="No Spacing"/>
        <w:LsdException Locked="false" Priority="60" Name="Light Shading"/>
        <w:LsdException Locked="false" Priority="61" Name="Light List"/>
        <w:LsdException Locked="false" Priority="62" Name="Light Grid"/>
        <w:LsdException Locked="false" Priority="63" Name="Medium Shading 1"/>
        <w:LsdException Locked="false" Priority="64" Name="Medium Shading 2"/>
        <w:LsdException Locked="false" Priority="65" Name="Medium List 1"/>
        <w:LsdException Locked="false" Priority="66" Name="Medium List 2"/>
        <w:LsdException Locked="false" Priority="67" Name="Medium Grid 1"/>
        <w:LsdException Locked="false" Priority="68" Name="Medium Grid 2"/>
        <w:LsdException Locked="false" Priority="69" Name="Medium Grid 3"/>
        <w:LsdException Locked="false" Priority="70" Name="Dark List"/>
        <w:LsdException Locked="false" Priority="71" Name="Colorful Shading"/>
        <w:LsdException Locked="false" Priority="72" Name="Colorful List"/>
        <w:LsdException Locked="false" Priority="73" Name="Colorful Grid"/>
        <w:LsdException Locked="false" Priority="60" Name="Light Shading Accent 1"/>
        <w:LsdException Locked="false" Priority="61" Name="Light List Accent 1"/>
        <w:LsdException Locked="false" Priority="62" Name="Light Grid Accent 1"/>
        <w:LsdException Locked="false" Priority="63" Name="Medium Shading 1 Accent 1"/>
        <w:LsdException Locked="false" Priority="64" Name="Medium Shading 2 Accent 1"/>
        <w:LsdException Locked="false" Priority="65" Name="Medium List 1 Accent 1"/>
        <w:LsdException Locked="false" SemiHidden="true" Name="Revision"/>
        <w:LsdException Locked="false" Priority="34" QFormat="true"
        Name="List Paragraph"/>
        <w:LsdException Locked="false" Priority="29" QFormat="true" Name="Quote"/>
        <w:LsdException Locked="false" Priority="30" QFormat="true"
        Name="Intense Quote"/>
        <w:LsdException Locked="false" Priority="66" Name="Medium List 2 Accent 1"/>
        <w:LsdException Locked="false" Priority="67" Name="Medium Grid 1 Accent 1"/>
        <w:LsdException Locked="false" Priority="68" Name="Medium Grid 2 Accent 1"/>
        <w:LsdException Locked="false" Priority="69" Name="Medium Grid 3 Accent 1"/>
        <w:LsdException Locked="false" Priority="70" Name="Dark List Accent 1"/>
        <w:LsdException Locked="false" Priority="71" Name="Colorful Shading Accent 1"/>
        <w:LsdException Locked="false" Priority="72" Name="Colorful List Accent 1"/>
        <w:LsdException Locked="false" Priority="73" Name="Colorful Grid Accent 1"/>
        <w:LsdException Locked="false" Priority="60" Name="Light Shading Accent 2"/>
        <w:LsdException Locked="false" Priority="61" Name="Light List Accent 2"/>
        <w:LsdException Locked="false" Priority="62" Name="Light Grid Accent 2"/>
        <w:LsdException Locked="false" Priority="63" Name="Medium Shading 1 Accent 2"/>
        <w:LsdException Locked="false" Priority="64" Name="Medium Shading 2 Accent 2"/>
        <w:LsdException Locked="false" Priority="65" Name="Medium List 1 Accent 2"/>
        <w:LsdException Locked="false" Priority="66" Name="Medium List 2 Accent 2"/>
        <w:LsdException Locked="false" Priority="67" Name="Medium Grid 1 Accent 2"/>
        <w:LsdException Locked="false" Priority="68" Name="Medium Grid 2 Accent 2"/>
        <w:LsdException Locked="false" Priority="69" Name="Medium Grid 3 Accent 2"/>
        <w:LsdException Locked="false" Priority="70" Name="Dark List Accent 2"/>
        <w:LsdException Locked="false" Priority="71" Name="Colorful Shading Accent 2"/>
        <w:LsdException Locked="false" Priority="72" Name="Colorful List Accent 2"/>
        <w:LsdException Locked="false" Priority="73" Name="Colorful Grid Accent 2"/>
        <w:LsdException Locked="false" Priority="60" Name="Light Shading Accent 3"/>
        <w:LsdException Locked="false" Priority="61" Name="Light List Accent 3"/>
        <w:LsdException Locked="false" Priority="62" Name="Light Grid Accent 3"/>
        <w:LsdException Locked="false" Priority="63" Name="Medium Shading 1 Accent 3"/>
        <w:LsdException Locked="false" Priority="64" Name="Medium Shading 2 Accent 3"/>
        <w:LsdException Locked="false" Priority="65" Name="Medium List 1 Accent 3"/>
        <w:LsdException Locked="false" Priority="66" Name="Medium List 2 Accent 3"/>
        <w:LsdException Locked="false" Priority="67" Name="Medium Grid 1 Accent 3"/>
        <w:LsdException Locked="false" Priority="68" Name="Medium Grid 2 Accent 3"/>
        <w:LsdException Locked="false" Priority="69" Name="Medium Grid 3 Accent 3"/>
        <w:LsdException Locked="false" Priority="70" Name="Dark List Accent 3"/>
        <w:LsdException Locked="false" Priority="71" Name="Colorful Shading Accent 3"/>
        <w:LsdException Locked="false" Priority="72" Name="Colorful List Accent 3"/>
        <w:LsdException Locked="false" Priority="73" Name="Colorful Grid Accent 3"/>
        <w:LsdException Locked="false" Priority="60" Name="Light Shading Accent 4"/>
        <w:LsdException Locked="false" Priority="61" Name="Light List Accent 4"/>
        <w:LsdException Locked="false" Priority="62" Name="Light Grid Accent 4"/>
        <w:LsdException Locked="false" Priority="63" Name="Medium Shading 1 Accent 4"/>
        <w:LsdException Locked="false" Priority="64" Name="Medium Shading 2 Accent 4"/>
        <w:LsdException Locked="false" Priority="65" Name="Medium List 1 Accent 4"/>
        <w:LsdException Locked="false" Priority="66" Name="Medium List 2 Accent 4"/>
        <w:LsdException Locked="false" Priority="67" Name="Medium Grid 1 Accent 4"/>
        <w:LsdException Locked="false" Priority="68" Name="Medium Grid 2 Accent 4"/>
        <w:LsdException Locked="false" Priority="69" Name="Medium Grid 3 Accent 4"/>
        <w:LsdException Locked="false" Priority="70" Name="Dark List Accent 4"/>
        <w:LsdException Locked="false" Priority="71" Name="Colorful Shading Accent 4"/>
        <w:LsdException Locked="false" Priority="72" Name="Colorful List Accent 4"/>
        <w:LsdException Locked="false" Priority="73" Name="Colorful Grid Accent 4"/>
        <w:LsdException Locked="false" Priority="60" Name="Light Shading Accent 5"/>
        <w:LsdException Locked="false" Priority="61" Name="Light List Accent 5"/>
        <w:LsdException Locked="false" Priority="62" Name="Light Grid Accent 5"/>
        <w:LsdException Locked="false" Priority="63" Name="Medium Shading 1 Accent 5"/>
        <w:LsdException Locked="false" Priority="64" Name="Medium Shading 2 Accent 5"/>
        <w:LsdException Locked="false" Priority="65" Name="Medium List 1 Accent 5"/>
        <w:LsdException Locked="false" Priority="66" Name="Medium List 2 Accent 5"/>
        <w:LsdException Locked="false" Priority="67" Name="Medium Grid 1 Accent 5"/>
        <w:LsdException Locked="false" Priority="68" Name="Medium Grid 2 Accent 5"/>
        <w:LsdException Locked="false" Priority="69" Name="Medium Grid 3 Accent 5"/>
        <w:LsdException Locked="false" Priority="70" Name="Dark List Accent 5"/>
        <w:LsdException Locked="false" Priority="71" Name="Colorful Shading Accent 5"/>
        <w:LsdException Locked="false" Priority="72" Name="Colorful List Accent 5"/>
        <w:LsdException Locked="false" Priority="73" Name="Colorful Grid Accent 5"/>
        <w:LsdException Locked="false" Priority="60" Name="Light Shading Accent 6"/>
        <w:LsdException Locked="false" Priority="61" Name="Light List Accent 6"/>
        <w:LsdException Locked="false" Priority="62" Name="Light Grid Accent 6"/>
        <w:LsdException Locked="false" Priority="63" Name="Medium Shading 1 Accent 6"/>
        <w:LsdException Locked="false" Priority="64" Name="Medium Shading 2 Accent 6"/>
        <w:LsdException Locked="false" Priority="65" Name="Medium List 1 Accent 6"/>
        <w:LsdException Locked="false" Priority="66" Name="Medium List 2 Accent 6"/>
        <w:LsdException Locked="false" Priority="67" Name="Medium Grid 1 Accent 6"/>
        <w:LsdException Locked="false" Priority="68" Name="Medium Grid 2 Accent 6"/>
        <w:LsdException Locked="false" Priority="69" Name="Medium Grid 3 Accent 6"/>
        <w:LsdException Locked="false" Priority="70" Name="Dark List Accent 6"/>
        <w:LsdException Locked="false" Priority="71" Name="Colorful Shading Accent 6"/>
        <w:LsdException Locked="false" Priority="72" Name="Colorful List Accent 6"/>
        <w:LsdException Locked="false" Priority="73" Name="Colorful Grid Accent 6"/>
        <w:LsdException Locked="false" Priority="19" QFormat="true"
        Name="Subtle Emphasis"/>
        <w:LsdException Locked="false" Priority="21" QFormat="true"
        Name="Intense Emphasis"/>
        <w:LsdException Locked="false" Priority="31" QFormat="true"
        Name="Subtle Reference"/>
        <w:LsdException Locked="false" Priority="32" QFormat="true"
        Name="Intense Reference"/>
        <w:LsdException Locked="false" Priority="33" QFormat="true" Name="Book Title"/>
        <w:LsdException Locked="false" Priority="37" SemiHidden="true"
        UnhideWhenUsed="true" Name="Bibliography"/>
        <w:LsdException Locked="false" Priority="39" SemiHidden="true"
        UnhideWhenUsed="true" QFormat="true" Name="TOC Heading"/>
        <w:LsdException Locked="false" Priority="41" Name="Plain Table 1"/>
        <w:LsdException Locked="false" Priority="42" Name="Plain Table 2"/>
        <w:LsdException Locked="false" Priority="43" Name="Plain Table 3"/>
        <w:LsdException Locked="false" Priority="44" Name="Plain Table 4"/>
        <w:LsdException Locked="false" Priority="45" Name="Plain Table 5"/>
        <w:LsdException Locked="false" Priority="40" Name="Grid Table Light"/>
        <w:LsdException Locked="false" Priority="46" Name="Grid Table 1 Light"/>
        <w:LsdException Locked="false" Priority="47" Name="Grid Table 2"/>
        <w:LsdException Locked="false" Priority="48" Name="Grid Table 3"/>
        <w:LsdException Locked="false" Priority="49" Name="Grid Table 4"/>
        <w:LsdException Locked="false" Priority="50" Name="Grid Table 5 Dark"/>
        <w:LsdException Locked="false" Priority="51" Name="Grid Table 6 Colorful"/>
        <w:LsdException Locked="false" Priority="52" Name="Grid Table 7 Colorful"/>
        <w:LsdException Locked="false" Priority="46"
        Name="Grid Table 1 Light Accent 1"/>
        <w:LsdException Locked="false" Priority="47" Name="Grid Table 2 Accent 1"/>
        <w:LsdException Locked="false" Priority="48" Name="Grid Table 3 Accent 1"/>
        <w:LsdException Locked="false" Priority="49" Name="Grid Table 4 Accent 1"/>
        <w:LsdException Locked="false" Priority="50" Name="Grid Table 5 Dark Accent 1"/>
        <w:LsdException Locked="false" Priority="51"
        Name="Grid Table 6 Colorful Accent 1"/>
        <w:LsdException Locked="false" Priority="52"
        Name="Grid Table 7 Colorful Accent 1"/>
        <w:LsdException Locked="false" Priority="46"
        Name="Grid Table 1 Light Accent 2"/>
        <w:LsdException Locked="false" Priority="47" Name="Grid Table 2 Accent 2"/>
        <w:LsdException Locked="false" Priority="48" Name="Grid Table 3 Accent 2"/>
        <w:LsdException Locked="false" Priority="49" Name="Grid Table 4 Accent 2"/>
        <w:LsdException Locked="false" Priority="50" Name="Grid Table 5 Dark Accent 2"/>
        <w:LsdException Locked="false" Priority="51"
        Name="Grid Table 6 Colorful Accent 2"/>
        <w:LsdException Locked="false" Priority="52"
        Name="Grid Table 7 Colorful Accent 2"/>
        <w:LsdException Locked="false" Priority="46"
        Name="Grid Table 1 Light Accent 3"/>
        <w:LsdException Locked="false" Priority="47" Name="Grid Table 2 Accent 3"/>
        <w:LsdException Locked="false" Priority="48" Name="Grid Table 3 Accent 3"/>
        <w:LsdException Locked="false" Priority="49" Name="Grid Table 4 Accent 3"/>
        <w:LsdException Locked="false" Priority="50" Name="Grid Table 5 Dark Accent 3"/>
        <w:LsdException Locked="false" Priority="51"
        Name="Grid Table 6 Colorful Accent 3"/>
        <w:LsdException Locked="false" Priority="52"
        Name="Grid Table 7 Colorful Accent 3"/>
        <w:LsdException Locked="false" Priority="46"
        Name="Grid Table 1 Light Accent 4"/>
        <w:LsdException Locked="false" Priority="47" Name="Grid Table 2 Accent 4"/>
        <w:LsdException Locked="false" Priority="48" Name="Grid Table 3 Accent 4"/>
        <w:LsdException Locked="false" Priority="49" Name="Grid Table 4 Accent 4"/>
        <w:LsdException Locked="false" Priority="50" Name="Grid Table 5 Dark Accent 4"/>
        <w:LsdException Locked="false" Priority="51"
        Name="Grid Table 6 Colorful Accent 4"/>
        <w:LsdException Locked="false" Priority="52"
        Name="Grid Table 7 Colorful Accent 4"/>
        <w:LsdException Locked="false" Priority="46"
        Name="Grid Table 1 Light Accent 5"/>
        <w:LsdException Locked="false" Priority="47" Name="Grid Table 2 Accent 5"/>
        <w:LsdException Locked="false" Priority="48" Name="Grid Table 3 Accent 5"/>
        <w:LsdException Locked="false" Priority="49" Name="Grid Table 4 Accent 5"/>
        <w:LsdException Locked="false" Priority="50" Name="Grid Table 5 Dark Accent 5"/>
        <w:LsdException Locked="false" Priority="51"
        Name="Grid Table 6 Colorful Accent 5"/>
        <w:LsdException Locked="false" Priority="52"
        Name="Grid Table 7 Colorful Accent 5"/>
        <w:LsdException Locked="false" Priority="46"
        Name="Grid Table 1 Light Accent 6"/>
        <w:LsdException Locked="false" Priority="47" Name="Grid Table 2 Accent 6"/>
        <w:LsdException Locked="false" Priority="48" Name="Grid Table 3 Accent 6"/>
        <w:LsdException Locked="false" Priority="49" Name="Grid Table 4 Accent 6"/>
        <w:LsdException Locked="false" Priority="50" Name="Grid Table 5 Dark Accent 6"/>
        <w:LsdException Locked="false" Priority="51"
        Name="Grid Table 6 Colorful Accent 6"/>
        <w:LsdException Locked="false" Priority="52"
        Name="Grid Table 7 Colorful Accent 6"/>
        <w:LsdException Locked="false" Priority="46" Name="List Table 1 Light"/>
        <w:LsdException Locked="false" Priority="47" Name="List Table 2"/>
        <w:LsdException Locked="false" Priority="48" Name="List Table 3"/>
        <w:LsdException Locked="false" Priority="49" Name="List Table 4"/>
        <w:LsdException Locked="false" Priority="50" Name="List Table 5 Dark"/>
        <w:LsdException Locked="false" Priority="51" Name="List Table 6 Colorful"/>
        <w:LsdException Locked="false" Priority="52" Name="List Table 7 Colorful"/>
        <w:LsdException Locked="false" Priority="46"
        Name="List Table 1 Light Accent 1"/>
        <w:LsdException Locked="false" Priority="47" Name="List Table 2 Accent 1"/>
        <w:LsdException Locked="false" Priority="48" Name="List Table 3 Accent 1"/>
        <w:LsdException Locked="false" Priority="49" Name="List Table 4 Accent 1"/>
        <w:LsdException Locked="false" Priority="50" Name="List Table 5 Dark Accent 1"/>
        <w:LsdException Locked="false" Priority="51"
        Name="List Table 6 Colorful Accent 1"/>
        <w:LsdException Locked="false" Priority="52"
        Name="List Table 7 Colorful Accent 1"/>
        <w:LsdException Locked="false" Priority="46"
        Name="List Table 1 Light Accent 2"/>
        <w:LsdException Locked="false" Priority="47" Name="List Table 2 Accent 2"/>
        <w:LsdException Locked="false" Priority="48" Name="List Table 3 Accent 2"/>
        <w:LsdException Locked="false" Priority="49" Name="List Table 4 Accent 2"/>
        <w:LsdException Locked="false" Priority="50" Name="List Table 5 Dark Accent 2"/>
        <w:LsdException Locked="false" Priority="51"
        Name="List Table 6 Colorful Accent 2"/>
        <w:LsdException Locked="false" Priority="52"
        Name="List Table 7 Colorful Accent 2"/>
        <w:LsdException Locked="false" Priority="46"
        Name="List Table 1 Light Accent 3"/>
        <w:LsdException Locked="false" Priority="47" Name="List Table 2 Accent 3"/>
        <w:LsdException Locked="false" Priority="48" Name="List Table 3 Accent 3"/>
        <w:LsdException Locked="false" Priority="49" Name="List Table 4 Accent 3"/>
        <w:LsdException Locked="false" Priority="50" Name="List Table 5 Dark Accent 3"/>
        <w:LsdException Locked="false" Priority="51"
        Name="List Table 6 Colorful Accent 3"/>
        <w:LsdException Locked="false" Priority="52"
        Name="List Table 7 Colorful Accent 3"/>
        <w:LsdException Locked="false" Priority="46"
        Name="List Table 1 Light Accent 4"/>
        <w:LsdException Locked="false" Priority="47" Name="List Table 2 Accent 4"/>
        <w:LsdException Locked="false" Priority="48" Name="List Table 3 Accent 4"/>
        <w:LsdException Locked="false" Priority="49" Name="List Table 4 Accent 4"/>
        <w:LsdException Locked="false" Priority="50" Name="List Table 5 Dark Accent 4"/>
        <w:LsdException Locked="false" Priority="51"
        Name="List Table 6 Colorful Accent 4"/>
        <w:LsdException Locked="false" Priority="52"
        Name="List Table 7 Colorful Accent 4"/>
        <w:LsdException Locked="false" Priority="46"
        Name="List Table 1 Light Accent 5"/>
        <w:LsdException Locked="false" Priority="47" Name="List Table 2 Accent 5"/>
        <w:LsdException Locked="false" Priority="48" Name="List Table 3 Accent 5"/>
        <w:LsdException Locked="false" Priority="49" Name="List Table 4 Accent 5"/>
        <w:LsdException Locked="false" Priority="50" Name="List Table 5 Dark Accent 5"/>
        <w:LsdException Locked="false" Priority="51"
        Name="List Table 6 Colorful Accent 5"/>
        <w:LsdException Locked="false" Priority="52"
        Name="List Table 7 Colorful Accent 5"/>
        <w:LsdException Locked="false" Priority="46"
        Name="List Table 1 Light Accent 6"/>
        <w:LsdException Locked="false" Priority="47" Name="List Table 2 Accent 6"/>
        <w:LsdException Locked="false" Priority="48" Name="List Table 3 Accent 6"/>
        <w:LsdException Locked="false" Priority="49" Name="List Table 4 Accent 6"/>
        <w:LsdException Locked="false" Priority="50" Name="List Table 5 Dark Accent 6"/>
        <w:LsdException Locked="false" Priority="51"
        Name="List Table 6 Colorful Accent 6"/>
        <w:LsdException Locked="false" Priority="52"
        Name="List Table 7 Colorful Accent 6"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Mention"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Smart Hyperlink"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Hashtag"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Unresolved Mention"/>
        <w:LsdException Locked="false" SemiHidden="true" UnhideWhenUsed="true"
        Name="Smart Link"/>
        </w:LatentStyles>
        </xml><![endif]-->
        <style>
        <!--
        /* Font Definitions */
        @font-face
            {font-family:"Cambria Math";
            panose-1:2 4 5 3 5 4 6 3 2 4;
            mso-font-charset:0;
            mso-generic-font-family:roman;
            mso-font-pitch:variable;
            mso-font-signature:-536869121 1107305727 33554432 0 415 0;}
        @font-face
            {font-family:Aptos;
            mso-font-charset:0;
            mso-generic-font-family:swiss;
            mso-font-pitch:variable;
            mso-font-signature:536871559 3 0 0 415 0;}
        /* Style Definitions */
        p.MsoNormal, li.MsoNormal, div.MsoNormal
            {mso-style-unhide:no;
            mso-style-qformat:yes;
            mso-style-parent:"";
            margin-top:0cm;
            margin-right:0cm;
            margin-bottom:8.0pt;
            margin-left:0cm;
            line-height:115%;
            mso-pagination:widow-orphan;
            font-size:12.0pt;
            font-family:"Aptos",sans-serif;
            mso-fareast-font-family:"Times New Roman";
            mso-fareast-theme-font:minor-fareast;
            mso-bidi-font-family:"Times New Roman";}
        p.msonormal0, li.msonormal0, div.msonormal0
            {mso-style-name:msonormal;
            mso-style-unhide:no;
            mso-margin-top-alt:auto;
            margin-right:0cm;
            mso-margin-bottom-alt:auto;
            margin-left:0cm;
            mso-pagination:widow-orphan;
            font-size:12.0pt;
            font-family:"Times New Roman",serif;
            mso-fareast-font-family:"Times New Roman";
            mso-fareast-theme-font:minor-fareast;}
        p.msochpdefault, li.msochpdefault, div.msochpdefault
            {mso-style-name:msochpdefault;
            mso-style-unhide:no;
            mso-margin-top-alt:auto;
            margin-right:0cm;
            mso-margin-bottom-alt:auto;
            margin-left:0cm;
            mso-pagination:widow-orphan;
            font-size:12.0pt;
            font-family:"Times New Roman",serif;
            mso-fareast-font-family:"Times New Roman";
            mso-fareast-theme-font:minor-fareast;}
        p.msopapdefault, li.msopapdefault, div.msopapdefault
            {mso-style-name:msopapdefault;
            mso-style-unhide:no;
            mso-margin-top-alt:auto;
            margin-right:0cm;
            margin-bottom:8.0pt;
            margin-left:0cm;
            line-height:115%;
            mso-pagination:widow-orphan;
            font-size:12.0pt;
            font-family:"Times New Roman",serif;
            mso-fareast-font-family:"Times New Roman";
            mso-fareast-theme-font:minor-fareast;}
        span.SpellE
            {mso-style-name:"";
            mso-spl-e:yes;}
        .MsoChpDefault
            {mso-style-type:export-only;
            mso-default-props:yes;
            font-size:12.0pt;
            mso-ansi-font-size:12.0pt;
            mso-bidi-font-size:12.0pt;
            mso-font-kerning:0pt;
            mso-ligatures:none;}
        .MsoPapDefault
            {mso-style-type:export-only;
            margin-bottom:8.0pt;
            line-height:115%;}
        @page WordSection1
            {size:595.3pt 841.9pt;
            margin:72.0pt 53.85pt 1.0cm 53.85pt;
            mso-header-margin:35.4pt;
            mso-footer-margin:35.4pt;
            mso-paper-source:0;}
        div.WordSection1
            {page:WordSection1;}
        /* List Definitions */
        @list l0
            {mso-list-id:1709987011;
            mso-list-template-ids:639544630;}
        ol
            {margin-bottom:0cm;}
        ul
            {margin-bottom:0cm;}
        -->
        </style>
        <!--[if gte mso 10]>
        <style>
        /* Style Definitions */
        table.MsoNormalTable
            {mso-style-name:"Tabela normal";
            mso-tstyle-rowband-size:0;
            mso-tstyle-colband-size:0;
            mso-style-noshow:yes;
            mso-style-priority:99;
            mso-style-parent:"";
            mso-padding-alt:0cm 5.4pt 0cm 5.4pt;
            mso-para-margin-top:0cm;
            mso-para-margin-right:0cm;
            mso-para-margin-bottom:8.0pt;
            mso-para-margin-left:0cm;
            line-height:115%;
            mso-pagination:widow-orphan;
            font-size:12.0pt;
            font-family:"Times New Roman",serif;}
        </style>
        <![endif]--><!--[if gte mso 9]><xml>
        <o:shapedefaults v:ext="edit" spidmax="1026"/>
        </xml><![endif]--><!--[if gte mso 9]><xml>
        <o:shapelayout v:ext="edit">
        <o:idmap v:ext="edit" data="1"/>
        </o:shapelayout></xml><![endif]-->
        </head>

            
            

        <body lang="PT-BR" style="tab-interval:35.4pt;word-wrap:break-word">

        <div class="WordSection1">

        <div style="border:solid windowtext 1.0pt;padding:1.0pt 4.0pt 1.0pt 4.0pt">

        <p class="MsoNormal" align="center" style="text-align:center"><b>TERMO DE ENTREGA E
        USO DE EQUIPAMENTO MÓVEL CORPORATIVO</b></p>

        </div>

        <p class="MsoNormal" style="text-align:justify">Eu, <b>${nome} ${sobrenome}</b>,
        portador(a) do RG nº <b>${RG}</b>, inscrito(a) no CPF nº <b>${CPF}</b>,
        matrícula funcional <b>${matricula}</b>, empregado(a) da empresa <b>${empresa}</b>,
        localizada no estado de <b>${estado}</b>, admitido(a) em <b>${data}</b>,
        declaro para os devidos fins que recebi da empresa o equipamento descrito
        abaixo:</p>

        <p class="MsoNormal"><b>Equipamento:</b> Notebook<br>
        <b>Marca/Modelo:</b> Dell <span class="SpellE">Inspiron</span> 15 3000<br>
        <b>Número de Série/IMEI:</b> DELL-5G8H2K9L<br>
        <b>Acessórios entregues:</b> Fonte carregadora e mochila de transporte</p>

        <p class="MsoNormal" style="text-align:justify"><b>CLÁUSULAS:</b></p>

        <ol style="margin-top:0cm" start="1" type="1">
        <li class="MsoNormal" style="text-align:justify;mso-list:l0 level1 lfo1;
            tab-stops:list 36.0pt"><span style="mso-fareast-font-family:&quot;Times New Roman&quot;">O
            equipamento é de propriedade exclusiva da empresa <b>${empresa}</b>, sendo
            concedido ao(à) empregado(a) apenas em regime de <b>comodato</b> para
            execução das atividades profissionais.<o:p></o:p></span></li>
        <li class="MsoNormal" style="text-align:justify;mso-list:l0 level1 lfo1;
            tab-stops:list 36.0pt"><span style="mso-fareast-font-family:&quot;Times New Roman&quot;">O
            uso do equipamento deve restringir-se às atividades laborais, sendo vedada
            a utilização para fins particulares que possam comprometer a segurança da
            informação ou a integridade do equipamento.<o:p></o:p></span></li>
        <li class="MsoNormal" style="text-align:justify;mso-list:l0 level1 lfo1;
            tab-stops:list 36.0pt"><span style="mso-fareast-font-family:&quot;Times New Roman&quot;">O(a)
            empregado(a) compromete-se a zelar pela boa conservação do equipamento e
            de seus acessórios, comunicando imediatamente à empresa qualquer dano,
            perda, roubo ou extravio.<o:p></o:p></span></li>
        <li class="MsoNormal" style="text-align:justify;mso-list:l0 level1 lfo1;
            tab-stops:list 36.0pt"><span style="mso-fareast-font-family:&quot;Times New Roman&quot;">Em
            caso de desligamento, transferência ou substituição, o equipamento deverá
            ser devolvido em perfeitas condições de uso, juntamente com todos os
            acessórios entregues.<o:p></o:p></span></li>
        <li class="MsoNormal" style="text-align:justify;mso-list:l0 level1 lfo1;
            tab-stops:list 36.0pt"><span style="mso-fareast-font-family:&quot;Times New Roman&quot;">O
            não cumprimento das obrigações acima poderá acarretar responsabilidade
            civil, trabalhista e/ou criminal, bem como descontos em folha de pagamento
            para ressarcimento de danos.<o:p></o:p></span></li>
        </ol>

        <p class="MsoNormal" style="text-align:justify">Por ser expressão da verdade,
        firmo o presente Termo em duas vias de igual teor, para que produza seus
        devidos efeitos legais.</p>

        <div style="margin-bottom:8.0pt">

        <div class="MsoNormal" align="center" style="margin-bottom:0cm;text-align:center"><span style="mso-fareast-font-family:&quot;Times New Roman&quot;">

        <hr size="1" width="100%" align="center">

        </span></div>

        </div>

        <p class="MsoNormal"><b>Local/Data:</b> ${estado}, ${data}</p>

        <p class="MsoNormal"><b>Colaborador(a):</b>
        __________________________________________<br>
        ${nome} ${sobrenome}</p>

        <p class="MsoNormal"><b>Empresa (${empresa}):</b>
        ___________________________________</p>

        <p class="MsoNormal"><span style="mso-no-proof:yes"><img width="78" height="67" src="data:image/png;base64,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"></span></p>

        </div>

        </body></html>
    `
    
    const blob = new Blob([html], { type: "application/msword;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "Contrato Equipamento - " + nome + " " + sobrenome + " - " + "Matrícula " + matricula + ".doc";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
}