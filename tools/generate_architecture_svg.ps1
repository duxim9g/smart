$ErrorActionPreference = "Stop"

$outDir = Join-Path $PSScriptRoot "..\\thesis_assets"
$outFile = Join-Path $outDir "fig_system_architecture.svg"

New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$svg = @'
<?xml version="1.0" encoding="UTF-8" standalone="no"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1600" height="1080" viewBox="0 0 1600 1080">
  <defs>
    <style>
      .title { font-family: "Microsoft YaHei","SimSun",sans-serif; font-size: 34px; font-weight: 700; fill: #1f2d3d; }
      .layer-title { font-family: "Microsoft YaHei","SimSun",sans-serif; font-size: 28px; font-weight: 700; fill: #1f2d3d; }
      .box-title { font-family: "Microsoft YaHei","SimSun",sans-serif; font-size: 24px; font-weight: 700; fill: #203040; }
      .box-text { font-family: "Microsoft YaHei","SimSun",sans-serif; font-size: 21px; fill: #314355; }
      .small-text { font-family: "Microsoft YaHei","SimSun",sans-serif; font-size: 20px; fill: #314355; }
      .note-text { font-family: "Times New Roman","Microsoft YaHei","SimSun",sans-serif; font-size: 20px; fill: #51606f; }
      .outline { stroke: #6c7f93; stroke-width: 2.5; }
      .arrow { stroke: #506273; stroke-width: 2.8; fill: none; marker-end: url(#arrowhead); }
    </style>
    <linearGradient id="bg" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#f9fbfd"/>
      <stop offset="100%" stop-color="#f2f6fa"/>
    </linearGradient>
    <linearGradient id="header1" x1="0" y1="0" x2="1" y2="0">
      <stop offset="0%" stop-color="#ffe99a"/>
      <stop offset="100%" stop-color="#f7d95a"/>
    </linearGradient>
    <linearGradient id="header2" x1="0" y1="0" x2="1" y2="0">
      <stop offset="0%" stop-color="#bfe2ff"/>
      <stop offset="100%" stop-color="#8ac4f5"/>
    </linearGradient>
    <linearGradient id="header3" x1="0" y1="0" x2="1" y2="0">
      <stop offset="0%" stop-color="#c9f0d6"/>
      <stop offset="100%" stop-color="#97dfb1"/>
    </linearGradient>
    <linearGradient id="header4" x1="0" y1="0" x2="1" y2="0">
      <stop offset="0%" stop-color="#e6d4ff"/>
      <stop offset="100%" stop-color="#c6adf8"/>
    </linearGradient>
    <marker id="arrowhead" markerWidth="12" markerHeight="12" refX="10" refY="6" orient="auto">
      <polygon points="0 0, 12 6, 0 12" fill="#506273"/>
    </marker>
    <filter id="shadow" x="-20%" y="-20%" width="140%" height="160%">
      <feDropShadow dx="0" dy="4" stdDeviation="6" flood-color="#9aa9b8" flood-opacity="0.22"/>
    </filter>
  </defs>

  <rect x="0" y="0" width="1600" height="1080" fill="url(#bg)"/>
  <text x="800" y="68" text-anchor="middle" class="title">大学智能排课系统总体架构</text>

  <rect x="210" y="110" rx="18" ry="18" width="1180" height="130" fill="#ffffff" class="outline" filter="url(#shadow)"/>
  <rect x="210" y="110" rx="18" ry="18" width="260" height="130" fill="url(#header1)" class="outline"/>
  <text x="340" y="180" text-anchor="middle" class="layer-title">用户界面层</text>
  <text x="560" y="158" class="box-text">管理员端</text>
  <text x="760" y="158" class="box-text">教师端</text>
  <text x="970" y="158" class="box-text">登录与权限入口</text>
  <text x="1180" y="158" class="box-text">课表与空闲教室查询</text>
  <text x="560" y="202" class="small-text">基础数据维护</text>
  <text x="760" y="202" class="small-text">个人课表查看</text>
  <text x="970" y="202" class="small-text">角色分流</text>
  <text x="1180" y="202" class="small-text">结果展示</text>

  <rect x="210" y="290" rx="18" ry="18" width="1180" height="170" fill="#ffffff" class="outline" filter="url(#shadow)"/>
  <rect x="210" y="290" rx="18" ry="18" width="260" height="170" fill="url(#header2)" class="outline"/>
  <text x="340" y="382" text-anchor="middle" class="layer-title">业务服务层</text>

  <rect x="520" y="325" rx="14" ry="14" width="220" height="100" fill="#eef7ff" class="outline"/>
  <text x="630" y="368" text-anchor="middle" class="box-title">认证与权限</text>
  <text x="630" y="402" text-anchor="middle" class="small-text">登录校验、角色控制</text>

  <rect x="780" y="325" rx="14" ry="14" width="240" height="100" fill="#eef7ff" class="outline"/>
  <text x="900" y="368" text-anchor="middle" class="box-title">基础数据管理</text>
  <text x="900" y="402" text-anchor="middle" class="small-text">教师、班级、课程、教室</text>

  <rect x="1060" y="325" rx="14" ry="14" width="280" height="100" fill="#eef7ff" class="outline"/>
  <text x="1200" y="368" text-anchor="middle" class="box-title">排课与查询服务</text>
  <text x="1200" y="402" text-anchor="middle" class="small-text">自动排课、手工调整、课表查询</text>

  <rect x="210" y="510" rx="18" ry="18" width="1180" height="210" fill="#ffffff" class="outline" filter="url(#shadow)"/>
  <rect x="210" y="510" rx="18" ry="18" width="260" height="210" fill="url(#header3)" class="outline"/>
  <text x="340" y="624" text-anchor="middle" class="layer-title">算法处理层</text>

  <rect x="520" y="550" rx="14" ry="14" width="200" height="130" fill="#f3fff6" class="outline"/>
  <text x="620" y="595" text-anchor="middle" class="box-title">候选筛选</text>
  <text x="620" y="629" text-anchor="middle" class="small-text">教师时间</text>
  <text x="620" y="659" text-anchor="middle" class="small-text">教室容量与类型</text>

  <rect x="760" y="550" rx="14" ry="14" width="220" height="130" fill="#f3fff6" class="outline"/>
  <text x="870" y="595" text-anchor="middle" class="box-title">约束与冲突检测</text>
  <text x="870" y="629" text-anchor="middle" class="small-text">教师、班级、教室冲突</text>
  <text x="870" y="659" text-anchor="middle" class="small-text">时间片占用检查</text>

  <rect x="1020" y="550" rx="14" ry="14" width="290" height="130" fill="#f3fff6" class="outline"/>
  <text x="1165" y="595" text-anchor="middle" class="box-title">任务排序与排课求解</text>
  <text x="1165" y="629" text-anchor="middle" class="small-text">回溯搜索 + 贪心补排</text>
  <text x="1165" y="659" text-anchor="middle" class="small-text">生成可行课表结果</text>

  <rect x="210" y="770" rx="18" ry="18" width="1180" height="170" fill="#ffffff" class="outline" filter="url(#shadow)"/>
  <rect x="210" y="770" rx="18" ry="18" width="260" height="170" fill="url(#header4)" class="outline"/>
  <text x="340" y="862" text-anchor="middle" class="layer-title">数据持久化层</text>

  <rect x="520" y="805" rx="14" ry="14" width="250" height="100" fill="#faf5ff" class="outline"/>
  <text x="645" y="848" text-anchor="middle" class="box-title">基础业务数据</text>
  <text x="645" y="882" text-anchor="middle" class="small-text">教师、班级、课程、教室、时间片</text>

  <rect x="815" y="805" rx="14" ry="14" width="220" height="100" fill="#faf5ff" class="outline"/>
  <text x="925" y="848" text-anchor="middle" class="box-title">教学任务数据</text>
  <text x="925" y="882" text-anchor="middle" class="small-text">开课安排与约束输入</text>

  <rect x="1080" y="805" rx="14" ry="14" width="260" height="100" fill="#faf5ff" class="outline"/>
  <text x="1210" y="848" text-anchor="middle" class="box-title">排课结果与日志</text>
  <text x="1210" y="882" text-anchor="middle" class="small-text">ScheduleEntry 与调整记录</text>

  <path d="M800 240 L800 286" class="arrow"/>
  <path d="M800 460 L800 506" class="arrow"/>
  <path d="M800 720 L800 766" class="arrow"/>

  <path d="M1200 425 L1200 540" class="arrow"/>
  <path d="M620 680 L620 795" class="arrow"/>
  <path d="M925 680 L925 795" class="arrow"/>
  <path d="M1210 680 L1210 795" class="arrow"/>

  <text x="800" y="1008" text-anchor="middle" class="note-text">B/S 模式下的分层架构将界面交互、业务处理、排课算法与数据存储进行解耦，便于系统维护与功能扩展。</text>
 </svg>
'@

Set-Content -Path $outFile -Value $svg -Encoding UTF8
Write-Output $outFile
