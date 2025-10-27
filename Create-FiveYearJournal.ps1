 param(
  [string]$NotebookName = "Five-Year Journal (2025–2029)",
  [ValidateSet("clean","christian")]
  [string[]]$Variant = @("clean","christian"),
  [int]$StartYear = 2025,
  [int]$Years = 5
)

# --- Helpers ---
function New-Notebook {
  param($Name)
  $nb = Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/me/onenote/notebooks" -Body (@{ displayName = $Name } | ConvertTo-Json)
  $nb.id
}
function New-Section {
  param($NotebookId,$Name)
  $sec = Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/me/onenote/notebooks/$NotebookId/sections" -Body (@{ displayName = $Name } | ConvertTo-Json)
  $sec.id
}
function New-DayPage {
  param($SectionId,$Html)
  $boundary = [guid]::NewGuid().ToString()
  $body = @"
--$boundary
Content-Disposition: form-data; name="Presentation"
Content-Type: text/html

$Html
--$boundary--
"@
  Invoke-MgGraphRequest -Method POST `
    -Uri "https://graph.microsoft.com/v1.0/me/onenote/sections/$SectionId/pages" `
    -ContentType "multipart/form-data; boundary=$boundary" `
    -Body $body | Out-Null
}
$HEAVY = "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
$monthNames = @("January","February","March","April","May","June","July","August","September","October","November","December")
$daysInMonth = @{ 1=31; 2=29; 3=31; 4=30; 5=31; 6=30; 7=31; 8=31; 9=30; 10=31; 11=30; 12=31 } # include leap Feb (2028)

# --- January KJV verses (short, devotional) ---
$JanuaryVerses = @(
  @{ t = @'
This is the day which the LORD hath made; we will rejoice and be glad in it.
'@; r = 'Psalm 118:24' },
  @{ t = @'
Trust in the LORD with all thine heart; and lean not unto thine own understanding.
'@; r = 'Proverbs 3:5' },
  @{ t = @'
Be careful for nothing; but in every thing by prayer and supplication with thanksgiving let your requests be made known unto God.
'@; r = 'Philippians 4:6' },
  @{ t = @'
Fear thou not; for I am with thee: be not dismayed; for I am thy God: I will strengthen thee; yea, I will help thee; yea, I will uphold thee with the right hand of my righteousness.
'@; r = 'Isaiah 41:10' },
  @{ t = @'
The LORD is my shepherd; I shall not want.
'@; r = 'Psalm 23:1' },
  @{ t = @'
But seek ye first the kingdom of God, and his righteousness; and all these things shall be added unto you.
'@; r = 'Matthew 6:33' },
  @{ t = @'
And we know that all things work together for good to them that love God, to them who are the called according to his purpose.
'@; r = 'Romans 8:28' },
  @{ t = @'
Rejoice evermore. Pray without ceasing. In every thing give thanks: for this is the will of God in Christ Jesus concerning you.
'@; r = '1 Thessalonians 5:16–18' },
  @{ t = @'
God is our refuge and strength, a very present help in trouble.
'@; r = 'Psalm 46:1' },
  @{ t = @'
Be strong and of a good courage; be not afraid, neither be thou dismayed: for the LORD thy God is with thee whithersoever thou goest.
'@; r = 'Joshua 1:9' },
  @{ t = @'
The LORD is my light and my salvation; whom shall I fear?
'@; r = 'Psalm 27:1a' },
  @{ t = @'
O taste and see that the LORD is good: blessed is the man that trusteth in him.
'@; r = 'Psalm 34:8' },
  @{ t = @'
It is of the LORD’S mercies that we are not consumed, because his compassions fail not. They are new every morning: great is thy faithfulness.
'@; r = 'Lamentations 3:22–23' },
  @{ t = @'
If any of you lack wisdom, let him ask of God, that giveth to all men liberally, and upbraideth not; and it shall be given him.
'@; r = 'James 1:5' },
  @{ t = @'
For God so loved the world, that he gave his only begotten Son, that whosoever believeth in him should not perish, but have everlasting life.
'@; r = 'John 3:16' },
  @{ t = @'
I will lift up mine eyes unto the hills, from whence cometh my help. My help cometh from the LORD, which made heaven and earth.
'@; r = 'Psalm 121:1–2' },
  @{ t = @'
Commit thy works unto the LORD, and thy thoughts shall be established.
'@; r = 'Proverbs 16:3' },
  @{ t = @'
Casting all your care upon him; for he careth for you.
'@; r = '1 Peter 5:7' },
  @{ t = @'
Delight thyself also in the LORD; and he shall give thee the desires of thine heart.
'@; r = 'Psalm 37:4' },
  @{ t = @'
I will never leave thee, nor forsake thee.
'@; r = 'Hebrews 13:5b' },
  @{ t = @'
Rejoicing in hope; patient in tribulation; continuing instant in prayer.
'@; r = 'Romans 12:12' },
  @{ t = @'
And let us not be weary in well doing: for in due season we shall reap, if we faint not.
'@; r = 'Galatians 6:9' },
  @{ t = @'
Let the words of my mouth, and the meditation of my heart, be acceptable in thy sight, O LORD, my strength, and my redeemer.
'@; r = 'Psalm 19:14' },
  @{ t = @'
Now unto him that is able to do exceeding abundantly above all that we ask or think, according to the power that worketh in us.
'@; r = 'Ephesians 3:20' },
  @{ t = @'
My grace is sufficient for thee: for my strength is made perfect in weakness.
'@; r = '2 Corinthians 12:9a' },
  @{ t = @'
Search me, O God, and know my heart: try me, and know my thoughts.
'@; r = 'Psalm 139:23' },
  @{ t = @'
Come unto me, all ye that labour and are heavy laden, and I will give you rest.
'@; r = 'Matthew 11:28' },
  @{ t = @'
He that dwelleth in the secret place of the most High shall abide under the shadow of the Almighty. I will say of the LORD, He is my refuge and my fortress: my God; in him will I trust.
'@; r = 'Psalm 91:1–2' },
  @{ t = @'
Now the God of hope fill you with all joy and peace in believing, that ye may abound in hope, through the power of the Holy Ghost.
'@; r = 'Romans 15:13' },
  @{ t = @'
He hath shewed thee, O man, what is good; and what doth the LORD require of thee, but to do justly, and to love mercy, and to walk humbly with thy God?
'@; r = 'Micah 6:8' },
  @{ t = @'
And whatsoever ye do in word or deed, do all in the name of the Lord Jesus, giving thanks to God and the Father by him.
'@; r = 'Colossians 3:17' }
)

function MakeHtml-Clean($title,$verseText,$verseRef,$startYear,$years) {
@"
<html><head><title>$title</title></head>
<body>
<p>| "&quot;$verseText&quot;"</p>
<p>| $verseRef</p>
<p><br/></p>
$(
  ($startYear..($startYear+$years-1) | ForEach-Object {
    "<h3>$_ —</h3><p><br/></p><p><br/></p><p>$HEAVY</p>"
  }) -join "`n"
)
</body></html>
"@
}

function MakeHtml-Christian($title,$verseText,$verseRef,$startYear,$years) {
@"
<html><head><title>$title</title></head>
<body>
<p>| "&quot;$verseText&quot;"</p>
<p>| $verseRef</p>
<p><br/></p>
$(
  ($startYear..($startYear+$years-1) | ForEach-Object {
    @"
<h3>$_ —</h3>
<p><b>Gratitude to God for today:</b></p>
<p><br/></p><p><br/></p>
<p><b>Prayer / Surrender:</b></p>
<p><br/></p><p><br/></p>
<p>$HEAVY</p>
"@
  }) -join "`n"
)
</body></html>
"@
}

# --- Create notebook + sections + pages ---
$nbId = New-Notebook -Name $NotebookName
Write-Host "Notebook created: $NotebookName ($nbId)"

for ($m=1; $m -le 12; $m++) {
  $secId = New-Section -NotebookId $nbId -Name $monthNames[$m-1]
  Write-Host " Section: $($monthNames[$m-1])"

  $days = $daysInMonth[$m]
  for ($d=1; $d -le $days; $d++) {
    $title = "$($monthNames[$m-1]) $d"
    # Scripture: January has verses; others placeholder
    if ($m -eq 1) {
      $v = $JanuaryVerses[$d-1]; $t = $v.t; $r = $v.r
    } else {
      $t = "$title — SCRIPTURE (KJV) GOES HERE"; $r = "—"
    }

    if ($Variant -contains "clean") {
      $html = MakeHtml-Clean $title $t $r $StartYear $Years
      New-DayPage -SectionId $secId -Html $html
      Start-Sleep -Milliseconds 150
    }
    if ($Variant -contains "christian") {
      $htmlC = MakeHtml-Christian "$title — Devotional" $t $r $StartYear $Years
      New-DayPage -SectionId $secId -Html $htmlC
      Start-Sleep -Milliseconds 150
    }
    Write-Host "  $title pages created"
  }
}
Write-Host "All done. Open OneNote and sync."
 
