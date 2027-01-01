import type { ReportDocument, Variable } from 'kvmb-report-editor';

export const SAMPLE_VARIABLES: Variable[] = [
    { variable_id: 1, variable_name: 'client_name', variable_desc: 'The client the report is for', variable_type: 'SINGLE_LINE' },
    { variable_id: 2, variable_name: 'report_date', variable_desc: 'The date on the cover', variable_type: 'DateTime' },
    { variable_id: 3, variable_name: 'prepared_by', variable_desc: 'The author of the report', variable_type: 'SINGLE_LINE' },
];

const tag = ({ variable_id, variable_name }: Variable) =>
    `<span class="variable-tag" contenteditable="false" data-variable="${variable_id}">{{${variable_name}}}</span>`;

const [client, date, author] = SAMPLE_VARIABLES.map(tag);

const cell = 'border:1px solid #b8c4c2;padding:4px 8px;';
const row = (cells: string[], tagName = 'td', extra = '') =>
    `<tr>${cells
        .map((text, index) => `<${tagName} style="${cell}${index ? 'text-align:right;' : ''}${extra}">${text}</${tagName}>`)
        .join('')}</tr>`;

const SALES = [
    ['North', '1,240.50', '1,395.00', '12.5%'],
    ['South', '980.00', '1,012.25', '3.3%'],
    ['West', '1,510.75', '1,466.00', '-3.0%'],
    ['Total', '3,731.25', '3,873.25', '3.8%'],
];

export const SAMPLE_DOCUMENT: ReportDocument = {
    html: `
<h1 style="color:#0b6b5d">Quarterly sales review</h1>
<div>Prepared for ${client} on ${date} by ${author}.</div>
<div><br></div>
<h2>Summary</h2>
<div>Sales grew in two of three regions. The North region led with its strongest quarter of the year, while the West slipped slightly after a large one-off order in the previous period.</div>
<div><br></div>
<ul><li>North grew on repeat orders.</li><li>South held steady on lower spend.</li><li>West needs a new pipeline before the next quarter.</li></ul>
<div><br></div>
<h2>Sales by region</h2>
<table style="border-collapse:collapse;width:620px"><tbody>
${row(['Region', 'Q1', 'Q2', 'Change'], 'th', 'background-color:#0b6b5d;color:#ffffff;')}
${SALES.map((cells) => row(cells, 'td', cells[0] == 'Total' ? 'font-weight:bold;' : '')).join('')}
</tbody></table>
<div><br></div>
<h2>Next steps</h2>
<ol><li>Agree the West region plan.</li><li>Review pricing for repeat customers.</li><li>Publish the next forecast.</li></ol>`.trim(),
    headerFooter: {
        header: '<div style="text-align:right;color:#666666">Quarterly sales review</div>',
        footer: '<div style="text-align:center">Page {{page}} of {{pages}}</div>',
    },
};
