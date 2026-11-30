import { createIdentifier, Disposable, generateRandomId, type IDocumentData } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import type {
  IDocAiCopilotAdapter,
  IDocAiCopilotContext,
  IDocAiRiskFinding,
} from '../types/doc-sdt';
import {
  extractDocFormValues,
  listDocSdtControls,
  listDocTables,
} from '../utils/doc-sdt-utils';

interface IParsedContractClauseLine {
  clauseTitle: string;
  text: string;
}

function extractContractClauseLines(snapshot: Partial<IDocumentData> | null | undefined): IParsedContractClauseLine[] {
  const body = snapshot?.body;
  if (!body) return [];
  const stream = body.dataStream || '';
  const paragraphs = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const lines: IParsedContractClauseLine[] = [];
  let currentHeading = snapshot?.title || '合同正文条款';

  for (let i = 0; i < paragraphs.length; i++) {
    const pStart = i === 0 ? 0 : paragraphs[i - 1].startIndex + 1;
    const pEnd = paragraphs[i].startIndex;
    const clean = stream
      .slice(pStart, pEnd)
      .replace(/[\r\n\u0000-\u001F]/g, '')
      .trim();
    if (!clean) continue;

    if (
      /^第[一二三四五六七八九十百零\d]+[条章节][\s：:]?\S*/.test(clean) ||
      /^[一二三四五六七八九十]+[、.．]\s*\S+/.test(clean)
    ) {
      const headingPart = clean.split(/[。：:；;]/)[0].trim();
      if (headingPart) {
        currentHeading = headingPart.slice(0, 40);
      }
    }

    lines.push({
      clauseTitle: currentHeading,
      text: clean,
    });
  }

  for (const tbl of listDocTables(snapshot)) {
    for (const row of tbl.rows) {
      const joined = row.cellTexts.filter(Boolean).join(' | ').trim();
      if (joined) {
        lines.push({
          clauseTitle: `表格条款 (${tbl.tableId})`,
          text: joined,
        });
      }
    }
  }

  return lines;
}

function parseChineseThousandths(ch: string): number | null {
  const map: Record<string, number> = {
    一: 1,
    二: 2,
    两: 2,
    三: 3,
    四: 4,
    五: 5,
    六: 6,
    七: 7,
    八: 8,
    九: 9,
    十: 10,
  };
  if (map[ch] !== undefined) return map[ch];
  const n = Number(ch);
  return Number.isFinite(n) ? n : null;
}

/**
 * Built-in zero-dependency offline legal clause risk auditor (`auditContractRisksOffline`).
 * Inspects contract body paragraphs, tables, and structured SDT controls for:
 * 1) Unilateral termination rights (`单方解除权失衡`)
 * 2) Unlimited or uncapped liability (`无限连带赔偿责任`)
 * 3) Missing dispute resolution / court / arbitration jurisdiction (`缺失争议管辖条款`)
 * 4) Excessive liquidated damages / overdue penalty > 30% (`违约金比例过高 > 30%`)
 * 5) Blank required structured SDT fields (`必填结构化要素未填写`)
 */
export function auditContractRisksOffline(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocAiRiskFinding[] {
  if (!snapshot?.body) return [];
  const findings: IDocAiRiskFinding[] = [];
  const clauseLines = extractContractClauseLines(snapshot);
  const fullText = clauseLines.map((l) => l.text).join('\n');

  const unilateralRe =
    /单方(?:有权)?(?:随时|任意|立即|无条件)?(?:解除|终止)|无需(?:事先)?(?:书面)?通知[^。；\n]{0,16}(?:解除|终止)|任意解除权|无条件解除|unilateral(?:ly)?\s+terminat/i;
  const unlimitedRe =
    /无限连带|无限责任|全部(?:直接及间接|间接|可得利益)?损失|一切(?:直接|间接|经济)?损失|赔偿(?:责任|金额)?不设上限|unlimited\s+liability/i;
  const jurisdictionRe =
    /人民法院|法院(?:起诉|诉讼|管辖)|仲裁委员会|仲裁院|提交.{0,12}仲裁|争议解决|管辖权|jurisdiction|arbitration/i;

  let flaggedUnilateral = false;
  let flaggedUnlimited = false;
  let flaggedPenalty = false;

  for (const line of clauseLines) {
    if (!flaggedUnilateral && unilateralRe.test(line.text)) {
      flaggedUnilateral = true;
      findings.push({
        id: `risk_${generateRandomId(5)}`,
        severity: 'high',
        category: 'unilateral_termination',
        clauseTitle: line.clauseTitle,
        excerpt: line.text.slice(0, 96),
        suggestion:
          '检测到不对等单方解除条款：建议限定于根本违约情形，补充书面催告宽限期（如15个工作日）及已履约部分的结算补偿机制。',
      });
    }

    if (!flaggedUnlimited && unlimitedRe.test(line.text)) {
      flaggedUnlimited = true;
      findings.push({
        id: `risk_${generateRandomId(5)}`,
        severity: 'high',
        category: 'unlimited_liability',
        clauseTitle: line.clauseTitle,
        excerpt: line.text.slice(0, 96),
        suggestion:
          '检测到无限连带或无上限赔偿表述：建议约定累计赔偿责任上限不超过本合同已支付含税总额的100%，并明确排除间接损失及可得利益损失。',
      });
    }

    if (!flaggedPenalty) {
      let highRateDetected: string | null = null;

      // Pattern A: explicit percentage > 30% near 违约金 / 滞纳金 / 赔偿金 / penalty
      const pctMatches = [
        ...line.text.matchAll(
          /(?:违约金|滞纳金|赔偿金|罚息|penalty)[^。；\n]{0,36}?(\d+(?:\.\d+)?)\s*%/gi
        ),
        ...line.text.matchAll(
          /(\d+(?:\.\d+)?)\s*%[^。；\n]{0,18}?(?:违约金|滞纳金|赔偿金|penalty)/gi
        ),
      ];
      for (const m of pctMatches) {
        const pct = Number(m[1]);
        if (Number.isFinite(pct) && pct > 30) {
          highRateDetected = `${pct}%`;
          break;
        }
      }

      // Pattern B: daily overdue rate whose annualized rate > 30% (e.g. 每日 0.2%, 日千分之五)
      if (!highRateDetected && /(?:违约|逾期|滞纳|迟延)/.test(line.text)) {
        const dailyPctMatch = line.text.match(/(?:每日|按日|每天)[^。；\n]{0,12}?(\d+(?:\.\d+)?)\s*%/);
        if (dailyPctMatch) {
          const dailyPct = Number(dailyPctMatch[1]);
          if (Number.isFinite(dailyPct) && dailyPct * 365 > 30) {
            highRateDetected = `日 ${dailyPct}%（折合年化 ${(dailyPct * 365).toFixed(1)}%）`;
          }
        }
        const permilleMatch = line.text.match(/(?:每日|按日|日)千分之([一二两三四五六七八九十\d.]+)/);
        if (!highRateDetected && permilleMatch) {
          const kVal = parseChineseThousandths(permilleMatch[1]);
          if (kVal !== null && kVal * 0.1 * 365 > 30) {
            highRateDetected = `日千分之${permilleMatch[1]}（折合年化 ${(kVal * 36.5).toFixed(1)}%）`;
          }
        }
      }

      if (highRateDetected) {
        flaggedPenalty = true;
        findings.push({
          id: `risk_${generateRandomId(5)}`,
          severity: 'high',
          category: 'excessive_penalty',
          clauseTitle: line.clauseTitle,
          excerpt: line.text.slice(0, 96),
          suggestion: `检测到过高违约金标准（${highRateDetected} > 30%）：依据《民法典》第585条司法解释参考上限，建议将违约金总额上限调降为不超过合同总价款的20%~30%。`,
        });
      }
    }
  }

  // Missing jurisdiction check on non-empty documents
  if (fullText.trim().length > 0 && !jurisdictionRe.test(fullText)) {
    findings.push({
      id: `risk_${generateRandomId(5)}`,
      severity: 'medium',
      category: 'missing_jurisdiction',
      clauseTitle: '争议解决与管辖条款',
      excerpt: '全文未检测到法院诉讼管辖或仲裁机构约定',
      suggestion:
        '建议在合同末尾增补争议解决与管辖条款（例如：“因本合同引起的争议协商不成的，提交合同签订地有管辖权的人民法院诉讼解决”）。',
    });
  }

  // Blank required SDT controls check
  const controls = listDocSdtControls(snapshot as IDocumentData);
  for (const ctrl of controls) {
    const isEmpty =
      ctrl.kind === 'checkbox'
        ? ctrl.value !== true
        : ctrl.showingPlaceholder || String(ctrl.value ?? '').trim() === '';
    if (ctrl.required && isEmpty) {
      findings.push({
        id: `risk_${generateRandomId(5)}`,
        severity: 'medium',
        category: 'blank_required_sdt',
        clauseTitle: `必填要素：${ctrl.alias}`,
        excerpt: ctrl.displayText || `【${ctrl.alias}】未填写`,
        suggestion: `合同关键必填控件「${ctrl.alias}」（#${ctrl.tag}）当前为空，请在签署归档前核实补齐。`,
      });
    }
  }

  return findings;
}

/**
 * Built-in offline formal Chinese legal clause drafter (`draftContractClauseByPrompt`).
 */
export function draftContractClauseByPrompt(prompt: string): string {
  const q = (prompt || '').trim();
  if (/保密|商业秘密|confidential/i.test(q)) {
    return '第【】条 保密义务：双方对在本合同磋商、签署及履行过程中知悉的对方商业秘密、技术架构、源代码及客户数据负有严格保密义务。未经披露方事先书面许可，接收方不得向任何第三方披露或用于本合同以外之目的；本保密条款在本合同终止或解除后三（3）年内持续有效。';
  }
  if (/管辖|仲裁|诉讼|争议|dispute|jurisdiction/i.test(q)) {
    return '第【】条 法律适用与争议解决：本合同的订立、效力、解释、履行及争议解决均适用中华人民共和国法律。凡因本合同引起的或与本合同有关的任何争议，双方应首先友好协商解决；自一方发出协商书面通知之日起十五（15）个工作日内协商不成的，任何一方均有权向合同签订地有管辖权的人民法院提起诉讼。';
  }
  if (/违约|赔偿|滞纳|liability|penalty/i.test(q)) {
    return '第【】条 违约责任：任何一方违反本合同约定导致合同目的无法实现的，守约方有权书面催告其在十五（15）个工作日内予以纠正；逾期仍未纠正的，守约方有权解除合同并要求违约方支付本合同含税总金额百分之二十（20%）的违约金。除法定情形外，任何一方在本合同项下的累计赔偿责任总额不超过本合同含税总价款的100%。';
  }
  if (/付款|结算|分期|账期|payment/i.test(q)) {
    return '第【】条 价款支付与结算：本合同采用分阶段里程碑结算方式：（1）合同生效后五（5）个工作日内支付合同总额的30%作为首付款；（2）系统上线初验合格后五（5）个工作日内支付合同总额的50%；（3）终验合格并收到合规增值税专用发票后十（10）个工作日内结清剩余20%尾款。';
  }
  if (/知识产权|著作权|源码|专利|ip/i.test(q)) {
    return '第【】条 知识产权归属：双方在合作前各自既有的背景知识产权仍归各自所有。乙方依本合同专门为甲方定制开发的业务交付成果，在甲方按约付清全部合同款项后，其著作权归甲方享有；乙方保留底层通用组件与技术框架的独立知识产权，并授予甲方永久、非独占的内部商业使用许可。';
  }
  if (/数据安全|个人信息|隐私|等保/i.test(q)) {
    return '第【】条 数据安全与合规：乙方在履行本合同过程中处理甲方业务数据或个人信息的，应严格遵守《数据安全法》及《个人信息保护法》相关规定，采取加密传输、最小权限访问控制及安全审计措施，严禁未经授权留存、导出或向第三方提供甲方业务数据。';
  }
  if (/不可抗力|force\s*majeure/i.test(q)) {
    return '第【】条 不可抗力：因自然灾害、战争、政府行为或重大公共卫生事件等不能预见、不能避免并不能克服的客观情况导致一方迟延或无法履行本合同的，受影响方应在事件发生后五（5）个工作日内书面通知对方并提供权威证明，在不可抗力影响范围内免除相应违约责任。';
  }
  const topic = q || '专项履约约定';
  return `第【】条 ${topic}：双方应遵循诚实信用及公平对等原则履行「${topic}」相关义务，任何变更或补充须经双方授权代表签署书面补充协议并加盖合同专用章后方为有效，补充协议与本合同具有同等法律效力。`;
}

export interface IDocAiCopilotService {
  readonly adapter$: Observable<IDocAiCopilotAdapter>;
  getAdapter(): IDocAiCopilotAdapter;
  setAdapter(adapter: IDocAiCopilotAdapter): void;
  auditContract(unitId: string, snapshot: IDocumentData): Promise<IDocAiRiskFinding[]>;
  draftClause(unitId: string, snapshot: IDocumentData, prompt: string): Promise<string>;
}

export const IDocAiCopilotService = createIdentifier<IDocAiCopilotService>(
  'yudao.univer-docs.ai-copilot.service'
);

export class DocAiCopilotService extends Disposable implements IDocAiCopilotService {
  private readonly _adapter$ = new BehaviorSubject<IDocAiCopilotAdapter>({
    name: 'offline-legal-auditor',
  });

  readonly adapter$ = this._adapter$.asObservable();

  constructor() {
    super();
    this.disposeWithMe({ dispose: () => this._adapter$.complete() });
  }

  getAdapter(): IDocAiCopilotAdapter {
    return this._adapter$.getValue();
  }

  setAdapter(adapter: IDocAiCopilotAdapter): void {
    this._adapter$.next({
      name: adapter.name ?? 'custom-ai-copilot',
      ...adapter,
    });
  }

  private _buildContext(unitId: string, snapshot: IDocumentData): IDocAiCopilotContext {
    return {
      unitId,
      snapshot,
      formValues: extractDocFormValues(snapshot),
      defaultAudit: () => auditContractRisksOffline(snapshot),
      defaultDraft: (prompt: string) => draftContractClauseByPrompt(prompt),
    };
  }

  async auditContract(unitId: string, snapshot: IDocumentData): Promise<IDocAiRiskFinding[]> {
    const adapter = this._adapter$.getValue();
    const ctx = this._buildContext(unitId, snapshot);
    if (adapter.auditContract) {
      const plainText = extractContractClauseLines(snapshot)
        .map((l) => l.text)
        .join('\n');
      return adapter.auditContract(plainText, ctx);
    }
    return ctx.defaultAudit();
  }

  async draftClause(unitId: string, snapshot: IDocumentData, prompt: string): Promise<string> {
    const adapter = this._adapter$.getValue();
    const ctx = this._buildContext(unitId, snapshot);
    if (adapter.draftClause) {
      return adapter.draftClause(prompt, ctx);
    }
    return ctx.defaultDraft(prompt);
  }
}
