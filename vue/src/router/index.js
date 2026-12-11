import { createRouter, createWebHistory } from 'vue-router'

// 路由懒加载：各页面组件拆分为独立 chunk，首屏只加载当前页
// ===== General =====
const CfBiaogeLi = () => import(/* webpackChunkName: "general" */ '../components/general/CfBiaogeLi.vue')
const CfDuogeWenj = () => import(/* webpackChunkName: "general" */ '../components/general/CfDuogeWenj.vue')
const NcengjiwenjjFzzt = () => import(/* webpackChunkName: "general" */ '../components/general/NcengjiwenjjFzzt.vue')
const BiaogegesiZh = () => import(/* webpackChunkName: "general" */ '../components/general/BiaogegesiZh.vue')
const ZhPdfExcel = () => import(/* webpackChunkName: "general" */ '../components/general/ZhPdfExcel.vue')

// ===== Finance =====
const CwKgzSx = () => import(/* webpackChunkName: "finance" */ '../components/finance/CwKgzSx.vue')
const CwGysQzy = () => import(/* webpackChunkName: "finance" */ '../components/finance/CwGysQzy.vue')
const CwYhlsZyxg = () => import(/* webpackChunkName: "finance" */ '../components/finance/CwYhlsZyxg.vue')
const PlCfPizhu = () => import(/* webpackChunkName: "finance" */ '../components/finance/PlCfPizhu.vue')
const CwYzpzPmh = () => import(/* webpackChunkName: "finance" */ '../components/finance/CwYzpzPmh.vue')
const Hbgs = () => import(/* webpackChunkName: "finance" */ '../components/finance/Hbgs.vue')

// ===== Finance - cwgjx =====
const CwgjxYuzhi = () => import(/* webpackChunkName: "cwgjx" */ '../components/finance/cwgjx/CwgjxYuzhi.vue')
const CwgjxBijiao = () => import(/* webpackChunkName: "cwgjx" */ '../components/finance/cwgjx/CwgjxBijiao.vue')
const CwgjxBxcf = () => import(/* webpackChunkName: "cwgjx" */ '../components/finance/cwgjx/CwgjxBxcf.vue')
const CwgjxDgfCf = () => import(/* webpackChunkName: "cwgjx" */ '../components/finance/cwgjx/CwgjxDgfCf.vue')

// ===== Finance - cxm =====
const HsHuizongCxm = () => import(/* webpackChunkName: "cxm" */ '../components/finance/cxm/HsHuizongCxm.vue')
const HsHuizongCxmChecker = () => import(/* webpackChunkName: "cxm" */ '../components/finance/cxm/HsHuizongCxmChecker.vue')

// ===== Finance - jxkh =====
const JxkhSjpp = () => import(/* webpackChunkName: "jxkh" */ '../components/finance/jxkh/JxkhSjpp.vue')
const JxkhWgl = () => import(/* webpackChunkName: "jxkh" */ '../components/finance/jxkh/JxkhWgl.vue')
const JxkhHbbg = () => import(/* webpackChunkName: "jxkh" */ '../components/finance/jxkh/JxkhHbbg.vue')
const JxkhTenure = () => import(/* webpackChunkName: "jxkh" */ '../components/finance/jxkh/JxkhTenure.vue')

// ===== HR =====
const CfDuogeWenjZz = () => import(/* webpackChunkName: "hr" */ '../components/hr/CfDuogeWenjZz.vue')
const CfZdnrfyqNrcsWsx = () => import(/* webpackChunkName: "hr" */ '../components/hr/CfZdnrfyqNrcsWsx.vue')
const HrGzbPipei = () => import(/* webpackChunkName: "hr" */ '../components/hr/HrGzbPipei.vue')
const HrGzbcfSplit = () => import(/* webpackChunkName: "hr-hyp" */ '../components/hr/hyp/HrGzbcfSplit.vue')
const CfXxjHyp = () => import(/* webpackChunkName: "hr-hyp" */ '../components/hr/hyp/CfXxjHyp.vue')
const HrWordMerge = () => import(/* webpackChunkName: "hr-hyp" */ '../components/hr/hyp/HrWordMerge.vue')

const routes = [
  // 主页（企业宣传页）已移除；根路径直接进入"拆成多个工作表"
  { path: '/', redirect: '/general/split-sheets' },

  // ===== 通用功能 =====
  { path: '/general/split-sheets', name: 'general-split-sheets', component: CfBiaogeLi },
  { path: '/general/split-files', name: 'general-split-files', component: CfDuogeWenj },
  { path: '/general/extract', name: 'general-extract', component: NcengjiwenjjFzzt },
  { path: '/general/convert-format', name: 'general-convert-format', component: BiaogegesiZh },
  { path: '/general/pdf-excel', name: 'general-pdf-excel', component: ZhPdfExcel },

  // ===== 财务功能 =====
  { path: '/finance/date-filter', name: 'finance-date-filter', component: CwKgzSx },
  { path: '/finance/merge-supplier', name: 'finance-merge-supplier', component: CwGysQzy },
  { path: '/finance/bank-flow', name: 'finance-bank-flow', component: CwYhlsZyxg },
  { path: '/finance/comment', name: 'finance-comment', component: PlCfPizhu },
  { path: '/finance/yzpz', name: 'finance-yzpz', component: CwYzpzPmh },
  // 财务工具箱
  { path: '/finance/toolbox/fee-split', name: 'finance-toolbox-fee-split', component: CwgjxYuzhi },
  { path: '/finance/toolbox/data-compare', name: 'finance-toolbox-data-compare', component: CwgjxBijiao },
  { path: '/finance/toolbox/expense-split', name: 'finance-toolbox-expense-split', component: CwgjxBxcf },
  { path: '/finance/toolbox/labor-split', name: 'finance-toolbox-labor-split', component: CwgjxDgfCf },
  // 绩效考核
  { path: '/finance/jxkh/sjpp', name: 'finance-jxkh-sjpp', component: JxkhSjpp },
  { path: '/finance/jxkh/wgl', name: 'finance-jxkh-wgl', component: JxkhWgl },
  { path: '/finance/jxkh/hbbg', name: 'finance-jxkh-hbbg', component: JxkhHbbg },
  { path: '/finance/jxkh/tenure', name: 'finance-jxkh-tenure', component: JxkhTenure },
  // 核算汇总
  { path: '/finance/cxm/summary', name: 'finance-cxm-summary', component: HsHuizongCxm },
  { path: '/finance/cxm/checker', name: 'finance-cxm-checker', component: HsHuizongCxmChecker },
  // 合并个税
  { path: '/finance/hbgs', name: 'finance-hbgs', component: Hbgs },

  // ===== 人事功能 =====
  { path: '/hr/split-files', name: 'hr-split-files', component: CfDuogeWenjZz },
  { path: '/hr/split-config', name: 'hr-split-config', component: CfZdnrfyqNrcsWsx },
  { path: '/hr/gzbcf-split', name: 'hr-gzbcf-split', component: HrGzbcfSplit },
  { path: '/hr/xxj-split', name: 'hr-xxj-split', component: CfXxjHyp },
  { path: '/hr/word-merge', name: 'hr-word-merge', component: HrWordMerge },
  { path: '/hr/gzb-pipei', name: 'hr-gzb-pipei', component: HrGzbPipei },
]

const router = createRouter({
  history: createWebHistory(),
  routes
})

export default router
