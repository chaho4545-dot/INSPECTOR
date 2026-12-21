# 교육자료 PPT 만들기 (PowerPoint 필요)
# 사용: powershell -ExecutionPolicy Bypass -File build_edu.ps1 -Out ..\..\public\edu   [-Only proc-s|all] [-Png]
param([string]$Out,[string]$Only='',[switch]$Png)
$ErrorActionPreference='Stop'
$sp=Split-Path -Parent $MyInvocation.MyCommand.Path
$pub='d:\qe-firebase\qe-firebase\public'
$ix=[IO.File]::ReadAllText("$pub\index.html",[Text.Encoding]::UTF8);$a=$ix.IndexOf('>',$ix.IndexOf('id="bank"'))+1;$B=$ix.Substring($a,$ix.IndexOf('</script>',$a)-$a)|ConvertFrom-Json   # 앱의 기본 문제은행
$P=[IO.File]::ReadAllText("$sp\points.json",[Text.Encoding]::UTF8)|ConvertFrom-Json
$S=$B.settings
$Q=@($B.questions)

function C([string]$h){[int]([Convert]::ToInt32($h.Substring(0,2),16)+256*[Convert]::ToInt32($h.Substring(2,2),16)+65536*[Convert]::ToInt32($h.Substring(4,2),16))}
$NAVY=C '0B1F4B';$INK=C '0F1A33';$MUT=C '5A6683';$LINE=C 'D6DCEA';$SOFT=C 'F3F5F9';$ACC=C 'E0115F';$OK=C '0B7A55';$OKS=C 'E3F4EC';$BLS=C 'EEF2FB';$WHITE=C 'FFFFFF';$ICE=C 'B9C4E4'
$FONT='맑은 고딕'

# ---- 업무명(시험 구분) ----
$TR=[ordered]@{
 'proc-s'=@{file='01_수입검사·순회검사(소형)';name='수입검사 · 공정(순회)검사 소형';note='수입검사는 공정(순회)검사 소형과 같은 문제로 시험을 봅니다.'}
 'proc-l'=@{file='02_순회검사(대형)';name='공정(순회)검사 대형';note=''}
 'full-s'=@{file='03_전수검사';name='전수검사 (소형)';note=''}
 'self-s'=@{file='04_자주검사(소형)';name='자주검사 소형';note=''}
 'self-l'=@{file='05_자주검사(대형)';name='자주검사 대형';note=''}
 'final-l'=@{file='06_최종검사·GP12';name='최종검사 · GP12 (대형)';note='GP12는 최종검사와 같은 문제로 시험을 봅니다.'}
}
$SHORT=@{'proc-s'='수입·순회소';'proc-l'='순회대';'full-s'='전수';'self-s'='자주소';'self-l'='자주대';'final-l'='최종·GP12'}
$CATS=@('품질 기본','제품 식별','제품 구조','도면 해독','사출 이론','불량 유형','불량 판정(소형)','불량 판정(대형)','SPC','직무')

# 앱의 출제 규칙과 같게: 자주 소형 = 자주 대형 문제 + 불량 판정만 (소형)
function InT($q,$k){$t=@($q.t);$c=[string]$q.cat
  if($k -eq 'self-s'){return (($t -contains 'self-l') -and ($c -notmatch '\(대형\)')) -or (($c -match '\(소형\)') -and ($t -contains 'full-s'))}
  return $t -contains $k}
function IsCore($q,$k){$co=@($q.core);$c=[string]$q.cat
  if($k -eq 'self-s'){return (($co -contains 'self-l') -and ($c -notmatch '\(대형\)')) -or (($c -match '\(소형\)') -and (@($q.t) -contains 'full-s'))}
  return $co -contains $k}
function TracksOf($q){@($TR.Keys|?{InT $q $_})}
function SortQ($list){@($list|Sort-Object @{e={[array]::IndexOf($CATS,[string]$_.cat)}},@{e={$_.id}})}
function PointOf($q){$p=$P.($q.id);if($p){return $p};if($q.ex){return [string]$q.ex};return ''}

$pp=New-Object -ComObject PowerPoint.Application
function TB($sl,$x,$y,$w,$h,$txt,$size,$col,[switch]$Bold,$align=1,$anchor=1,$name=''){
  $s=$sl.Shapes.AddTextbox(1,$x,$y,$w,$h);$tf=$s.TextFrame;$tf.WordWrap=-1;$tf.AutoSize=0
  $tf.MarginLeft=0;$tf.MarginRight=0;$tf.MarginTop=0;$tf.MarginBottom=0;$tf.VerticalAnchor=$anchor
  $r=$tf.TextRange;$r.Text=$txt;$r.Font.Name=$FONT;$r.Font.NameFarEast=$FONT;$r.Font.Size=$size;$r.Font.Color.RGB=$col;$r.Font.Bold=[int][bool]$Bold;$r.ParagraphFormat.Alignment=$align
  $s.TextFrame2.AutoSize=2;try{$s.TextFrame2.TextRange.ParagraphFormat.WordWrap=-1}catch{};if($name){$s.Name=$name};$s}
function BOX($sl,$type,$x,$y,$w,$h,$fill,$line=-1,$lw=1,$name=''){
  $s=$sl.Shapes.AddShape($type,$x,$y,$w,$h);$s.Fill.ForeColor.RGB=$fill;$s.Fill.Solid()
  if($line -lt 0){$s.Line.Visible=0}else{$s.Line.Visible=-1;$s.Line.ForeColor.RGB=$line;$s.Line.Weight=$lw}
  $s.Shadow.Visible=0;if($type -eq 5){$s.Adjustments.Item(1)=0.18};if($name){$s.Name=$name};$s}
function SetTxt($s,$txt,$size,$col,[switch]$Bold,$align=1){$tf=$s.TextFrame;$tf.WordWrap=-1;$tf.MarginLeft=10;$tf.MarginRight=10;$tf.MarginTop=4;$tf.MarginBottom=4;$tf.VerticalAnchor=3
  $r=$tf.TextRange;$r.Text=$txt;$r.Font.Name=$FONT;$r.Font.NameFarEast=$FONT;$r.Font.Size=$size;$r.Font.Color.RGB=$col;$r.Font.Bold=[int][bool]$Bold;$r.ParagraphFormat.Alignment=$align;$s.TextFrame2.AutoSize=2;try{$s.TextFrame2.TextRange.ParagraphFormat.WordWrap=-1}catch{}}
function BG($sl,$col){$sl.FollowMasterBackground=0;$sl.Background.Fill.Solid();$sl.Background.Fill.ForeColor.RGB=$col}
function Notes($sl,$txt){try{$sl.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text=$txt}catch{}}
function Footer($sl,$deck,$i){
  $null=TB $sl 40 514 600 16 "검사원 자격인증 교육자료 · $deck" 9 $MUT -name 'Footer'
  $null=TB $sl 760 514 160 16 "$i" 9 $MUT -align 3 -name 'PageNo'}

function AddPic($sl,$path,$x,$y,$w,$h){
  $f=Join-Path $pub ($path -replace '/','\');if(-not(Test-Path $f)){return}
  $fr=BOX $sl 1 $x $y $w $h $WHITE $LINE 0.75 'PhotoFrame'
  $p=$sl.Shapes.AddPicture($f,0,-1,$x,$y);$p.LockAspectRatio=-1
  $sc=[Math]::Min(($w-12)/$p.Width,($h-12)/$p.Height);$p.Width=$p.Width*$sc
  $p.Left=$x+($w-$p.Width)/2;$p.Top=$y+($h-$p.Height)/2;$p.Name='Photo'
  try{$p.AlternativeText='문항 사진'}catch{}}

function QSlide($pres,$q,$n,$deck,$k,$pg){
  $sl=$pres.Slides.Add($pres.Slides.Count+1,12);BG $sl $WHITE
  $imgs=@(@($q.img)|?{$_})
  $W=if($imgs.Count){520}else{880}
  # 머리표: 번호·분류 / 필수 출제 / 업무 구분
  $chip=BOX $sl 5 40 26 10 26 $NAVY -name 'QChip';SetTxt $chip "Q$n  ·  $($q.cat)" 12 $WHITE -Bold;$chip.TextFrame.WordWrap=0;$chip.TextFrame.AutoSize=1
  $cx=$chip.Left+$chip.Width+8
  if($k -and (IsCore $q $k)){$b=BOX $sl 5 $cx 26 10 26 $ACC -name 'CoreBadge';SetTxt $b '필수 출제' 11 $WHITE -Bold;$b.TextFrame.WordWrap=0;$b.TextFrame.AutoSize=1;$cx=$b.Left+$b.Width+8}
  if($k -and -not (InT $q $k)){$b=BOX $sl 5 $cx 26 10 26 $LINE -name 'RefBadge';SetTxt $b '참고 · 현재 시험에는 출제되지 않음' 11 $INK -Bold;$b.TextFrame.WordWrap=0;$b.TextFrame.AutoSize=1;$cx=$b.Left+$b.Width+8}
  if(-not $k){$tags=(TracksOf $q|%{$SHORT[$_]}) -join ' · ';$t=TB $sl $cx 30 (920-$cx-120) 20 "출제: $tags" 11 $MUT -name 'Tracks'}
  $null=TB $sl 800 30 120 18 "문제은행 $($q.id)" 10 $MUT -align 3 -name 'BankId'
  # 문제
  $qs=[string]$q.q;$fs=if($qs.Length -gt 70){18}elseif($qs.Length -gt 40){20}else{22}
  $null=TB $sl 40 66 $W 92 $qs $fs $INK -Bold -name 'Question'
  # 보기
  $o=@($q.o);$cnt=$o.Count;$oh=if($cnt -gt 4){46}else{58};$gap=if($cnt -gt 4){8}else{10};$y0=168
  $nums=@('①','②','③','④','⑤','⑥')
  for($i=0;$i -lt $cnt;$i++){$y=$y0+$i*($oh+$gap)
    $r=BOX $sl 5 40 $y $W $oh $SOFT $LINE 0.75 ("Option"+($i+1));SetTxt $r ("$($nums[$i])  "+$o[$i]) 16 $INK}
  $a=[int]$q.a;$ya=$y0+$a*($oh+$gap)
  $ans=BOX $sl 5 40 $ya $W $oh $OKS $OK 2.25 'Answer';SetTxt $ans ("$($nums[$a])  "+$o[$a]) 16 $OK -Bold
  $ans.TextFrame.MarginRight=70
  $tag=BOX $sl 5 ($W+40-62) ($ya+($oh-24)/2) 52 24 $OK -name 'AnswerTag';SetTxt $tag '정답' 11 $WHITE -Bold -align 2;$tag.TextFrame.MarginLeft=0;$tag.TextFrame.MarginRight=0
  # 핵심 포인트
  $pt=PointOf $q;$pb=$null
  if($pt){$pb=BOX $sl 5 40 444 880 62 $BLS -name 'KeyPoint';$tf=$pb.TextFrame;$tf.WordWrap=-1;$tf.MarginLeft=14;$tf.MarginRight=14;$tf.VerticalAnchor=3
    $r=$tf.TextRange;$r.Text="핵심 포인트   $pt";$r.Font.Name=$FONT;$r.Font.NameFarEast=$FONT;$r.Font.Size=14;$r.Font.Color.RGB=$INK;$r.ParagraphFormat.Alignment=1
    $r.Characters(1,6).Font.Bold=-1;$r.Characters(1,6).Font.Color.RGB=$NAVY;$pb.TextFrame2.AutoSize=2;try{$pb.TextFrame2.TextRange.ParagraphFormat.WordWrap=-1}catch{}}
  # 사진
  if($imgs.Count -eq 1){AddPic $sl $imgs[0] 580 66 340 364}
  elseif($imgs.Count -ge 2){AddPic $sl $imgs[0] 580 66 340 178;AddPic $sl $imgs[1] 580 252 340 178}
  # 클릭하면 정답·핵심 포인트가 나타남
  $seq=$sl.TimeLine.MainSequence
  $null=$seq.AddEffect($ans,10,0,1);$null=$seq.AddEffect($tag,10,0,2);if($pb){$null=$seq.AddEffect($pb,10,0,2)}
  Footer $sl $deck $pg
  Notes $sl ("정답: $($nums[$a]) $($o[$a])"+$(if($pt){"`n핵심 포인트: $pt"}else{''})+"`n(문제은행 $($q.id) · 출처 $($q.src))")
  $sl}

function Section($pres,$title,$sub,$deck,$pg){
  $sl=$pres.Slides.Add($pres.Slides.Count+1,12);BG $sl $NAVY
  $null=TB $sl 60 190 840 70 $title 40 $WHITE -Bold -name 'SectionTitle'
  $null=TB $sl 60 268 840 30 $sub 18 $ICE -name 'SectionSub'
  $null=TB $sl 40 514 600 16 "검사원 자격인증 교육자료 · $deck" 9 $ICE -name 'Footer'
  $null=TB $sl 760 514 160 16 "$pg" 9 $ICE -align 3 -name 'PageNo'
  $sl}

function Build($k){
  $isAll=-not $k
  if($isAll){$list=SortQ $Q;$deck='전체 91문항';$fname='00_전체_91문항'}
  else{$list=@($Q|?{InT $_ $k});if($k -eq 'proc-s'){$list+=@($Q|?{$_.id -eq 'q090'})};$list=SortQ $list;$deck=$TR[$k].name;$fname=$TR[$k].file}
  $core=@($list|?{$k -and (IsCore $_ $k)}).Count;$rng=@($list|?{-not $k -or (InT $_ $k)}).Count
  $pres=$pp.Presentations.Add(0);$pres.PageSetup.SlideWidth=960;$pres.PageSetup.SlideHeight=540
  $pg=1
  # 표지
  $sl=$pres.Slides.Add(1,12);BG $sl $NAVY
  $null=TB $sl 60 120 840 30 '검사원 자격인증 · 필기시험 교육자료' 18 $ICE -name 'Kicker'
  $null=TB $sl 60 160 840 120 $deck 48 $WHITE -Bold -name 'Title'
  $sub=if($isAll){"문제은행 91문항 전체 · 업무명(시험 구분)별 출제 범위 표시"}else{"출제 범위 ${rng}문항 · 시험 $($S.total)문항 · $($S.minutes)분"}
  $null=TB $sl 60 290 840 30 $sub 20 $WHITE -name 'Subtitle'
  if(-not $isAll -and $TR[$k].note){$null=TB $sl 60 330 840 24 $TR[$k].note 14 $ICE -name 'TrackNote'}
  $null=TB $sl 60 470 840 20 '화면에서 클릭하면 정답과 핵심 포인트가 나타납니다' 12 $ICE -name 'HowTo'
  Notes $sl "발표 모드(F5)에서 문제를 먼저 보여 주고, 클릭하면 정답과 핵심 포인트가 나타납니다."
  # 출제 기준 (분류별 문항 수 막대)
  $pg++;$sl=$pres.Slides.Add($pres.Slides.Count+1,12);BG $sl $WHITE
  $null=TB $sl 40 30 880 44 $(if($isAll){'문제은행 구성'}else{'출제 기준'}) 32 $INK -Bold -name 'Title'
  $groups=@($CATS|%{$c=$_;$n=@($list|?{$_.cat -eq $c}).Count;if($n){[pscustomobject]@{c=$c;n=$n}}})
  $max=($groups|Measure-Object n -Maximum).Maximum;$y=96;$bh=[Math]::Min(30,[Math]::Floor(300/$groups.Count)-6)
  foreach($g in $groups){$null=TB $sl 40 $y 150 $bh $g.c 14 $INK -anchor 3 -name ('Cat '+$g.c)
    $bw=[Math]::Max(6,330*$g.n/$max);$null=BOX $sl 1 200 ($y+4) $bw ($bh-8) $NAVY -name ('Bar '+$g.c)
    $null=TB $sl (208+$bw) $y 60 $bh "$($g.n)" 14 $NAVY -Bold -anchor 3 -name ('Count '+$g.c);$y+=$bh+6}
  if($isAll){
    $yy=96;$null=TB $sl 620 $yy 300 24 '업무명별 출제 범위' 16 $INK -Bold -name 'TrackHead';$yy+=32
    foreach($t in $TR.Keys){$n=@($Q|?{InT $_ $t}).Count;$c=@($Q|?{IsCore $_ $t}).Count
      $b=BOX $sl 5 620 $yy 300 40 $SOFT -name ('Track '+$t);SetTxt $b "$($TR[$t].name)`n범위 ${n}문항 · 필수 ${c}문항" 12 $INK;$yy+=46}
  }else{
    $x=620;$cards=@(@{v="$rng";l='출제 범위 (문항)'},@{v="$core";l='필수 출제 (매번 나옴)'},@{v="$($S.total)";l="시험 문항 · $($S.minutes)분"})
    $yy=96;foreach($cd in $cards){$b=BOX $sl 5 $x $yy 300 92 $SOFT -name ('Stat '+$cd.l)
      $null=TB $sl ($x+20) ($yy+10) 260 46 $cd.v 36 $ACC -Bold -name ('StatV '+$cd.l);$null=TB $sl ($x+20) ($yy+58) 260 22 $cd.l 13 $MUT -name ('StatL '+$cd.l);$yy+=104}
    $null=TB $sl 40 416 880 80 "시험은 필수 출제 ${core}문항에 나머지 범위에서 정해진 문항을 더해 $($S.total)문항이 나옵니다. 보기와 문항 순서는 매번 섞입니다.`n필기 점수(60점 만점)와 육안검사(40점)를 합쳐 $($S.passScore)점 이상이면 합격 기준을 충족합니다." 14 $INK -name 'Rule'}
  Footer $sl $deck $pg
  # 분류별 문항
  $n=0
  foreach($c in $CATS){$qs=@($list|?{$_.cat -eq $c});if(-not $qs.Count){continue}
    $pg++;$cc=@($qs|?{$k -and (IsCore $_ $k)}).Count
    $null=Section $pres $c ("$($qs.Count)문항"+$(if($cc){" · 필수 출제 ${cc}문항"}else{''})) $deck $pg
    foreach($q in $qs){$n++;$pg++;$null=QSlide $pres $q $n $deck $k $pg}}
  # 마무리
  $pg++;$sl=$pres.Slides.Add($pres.Slides.Count+1,12);BG $sl $NAVY
  $null=TB $sl 60 150 840 60 '시험 전에 꼭 확인하세요' 36 $WHITE -Bold -name 'Title'
  $tips="필수 출제 문항은 시험에 매번 나옵니다`r불량 판정 사진은 한도견본과 함께 익혀 두세요`r판단이 애매하면 보류하고 상급자·품질 담당에게 확인합니다`r시험 후 육안검사(색각 포함)와 Gage R&R 실기가 이어집니다"
  $tb=TB $sl 60 230 840 220 $tips 20 $WHITE -name 'Tips';$pf=$tb.TextFrame.TextRange.ParagraphFormat;$pf.Bullet.Visible=-1;$pf.Bullet.Character=8226;$pf.SpaceAfter=10;$tb.TextFrame.Ruler.Levels(1).FirstMargin=0;$tb.TextFrame.Ruler.Levels(1).LeftMargin=22
  $null=TB $sl 40 514 600 16 "검사원 자격인증 교육자료 · $deck" 9 $ICE -name 'Footer'
  $null=TB $sl 760 514 160 16 "$pg" 9 $ICE -align 3 -name 'PageNo'
  $path=Join-Path $Out "$fname.pptx";if(Test-Path $path){Remove-Item $path -Force}
  $pres.SaveAs($path,24)
  if($Png){$d=Join-Path $sp ("png_"+$(if($k){$k}else{'all'}));New-Item -ItemType Directory -Force $d|Out-Null;Get-ChildItem $d|Remove-Item -Force
    foreach($i in 1..$pres.Slides.Count){$pres.Slides.Item($i).Export((Join-Path $d ("s{0:000}.png" -f $i)),'PNG',1280,720)}}
  $cnt=$pres.Slides.Count;$pres.Close();"$fname : $cnt slides, $($list.Count) q, core $core"
}
New-Item -ItemType Directory -Force $Out|Out-Null
$keys=if($Only -eq 'all'){@('')}elseif($Only){@($Only)}else{@('')+@($TR.Keys)}
foreach($k in $keys){Build $k}
$pp.Quit()
