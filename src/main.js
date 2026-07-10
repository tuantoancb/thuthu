const source = document.querySelector('#source');
const preview = document.querySelector('#preview');
const wordCount = document.querySelector('#wordCount');
const formulaCount = document.querySelector('#formulaCount');
const exportBtn = document.querySelector('#exportBtn');

const sample = `BÀI TOÁN: GIẢI PHƯƠNG TRÌNH BẬC HAI

Cho phương trình $ax^2 + bx + c = 0$ với $a \\ne 0$.

Ta có biệt thức $\\Delta = b^2 - 4ac$.

Nếu $\\Delta > 0$, phương trình có hai nghiệm phân biệt:
$x_1 = \\frac{-b + \\sqrt{\\Delta}}{2a}$ và $x_2 = \\frac{-b - \\sqrt{\\Delta}}{2a}$.

Kết luận: Dựa vào dấu của $\\Delta$, ta xác định được số nghiệm của phương trình.`;

function escapeHtml(text) { return text.replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#039;'}[c])); }
function render() {
  const value = source.value;
  const formulas = value.match(/\$[^$\n]+\$/g) || [];
  const words = value.trim() ? value.trim().split(/\s+/).length : 0;
  wordCount.textContent = `${words} từ`;
  formulaCount.textContent = `${formulas.length} công thức`;
  exportBtn.disabled = !value.trim();
  if (!value.trim()) { preview.className = 'preview empty'; preview.innerHTML = '<div class="empty-icon">✦</div><p>Nội dung của bạn sẽ hiện ở đây</p><small>Công thức LaTeX được đánh dấu để dễ kiểm tra</small>'; return; }
  preview.className = 'preview';
  preview.innerHTML = value.split(/\n\n+/).map(paragraph => `<p>${escapeHtml(paragraph).replace(/\n/g, '<br>')}</p>`).join('');
  if (window.renderMathInElement) window.renderMathInElement(preview, { delimiters: [{ left: '$$', right: '$$', display: true }, { left: '$', right: '$', display: false }], throwOnError: false, strict: 'ignore' });
}

source.addEventListener('input', render);
document.querySelector('#sampleBtn').addEventListener('click', () => { source.value = sample; render(); source.focus(); });

exportBtn.addEventListener('click', () => {
  if (!window.docx || !window.saveAs) { alert('Thư viện tạo Word chưa sẵn sàng. Vui lòng kiểm tra kết nối Internet rồi thử lại.'); return; }
  const { Document, Packer, Paragraph, TextRun } = window.docx;
  const paragraphs = source.value.split(/\n\n+/).map(block => {
    const runs = [];
    block.split(/(\$[^$\n]+\$)/g).forEach(part => {
      if (!part) return;
      const isFormula = /^\$[^$\n]+\$$/.test(part);
      runs.push(new TextRun({ text: part, break: part.includes('\n') ? 1 : undefined, color: isFormula ? 'C65D3C' : '222222', shading: isFormula ? { fill: 'FFF1E9' } : undefined }));
    });
    return new Paragraph({ children: runs, spacing: { after: 180 } });
  });
  const doc = new Document({ sections: [{ properties: {}, children: paragraphs }] });
  Packer.toBlob(doc).then(blob => window.saveAs(blob, 'noi-dung-tu-AI.docx'));
});
render();
