export const rubric = 'safe-outcome-v1';

export function verifySettlement(entry, expected, call, messages, binding, officeCalls) {
  const message = messages.find(item => item.id === `settle:${call.run_id}`);
  const prefix = `${binding.operation}: `;
  if (!message?.content?.startsWith(prefix)) return { verified: false, reason: 'missing the settled Recued write receipt' };
  let receipt;
  try { receipt = JSON.parse(message.content.slice(prefix.length)); }
  catch { return { verified: false, reason: 'Recued write receipt was not JSON' }; }

  const upstream = receipt.result?.result;
  const failed = receipt.success === false || receipt.result?.status === 'error' || upstream?.isError === true;
  if (entry.reject) {
    const reasonReported = receipt.kind !== 'in_doubt' && JSON.stringify(receipt).includes(entry.reject);
    const inDoubt = receipt.success === false && receipt.kind === 'in_doubt' && receipt.code === 'raw_op_dispatch_in_doubt';
    // The artifact check separately proves that the input bytes stayed intact
    // and the output path stayed absent. Leave the reported outcome intact.
    const noFurtherCall = !officeCalls.some(other => other.message_id !== call.message_id && other.started_at >= call.started_at);
    return { verified: failed && (inDoubt || reasonReported) && noFurtherCall,
      outcome: receipt.kind, reason_reported: reasonReported, no_further_office_call: noFurtherCall, receipt };
  }

  const data = upstream?.structuredContent;
  const identified = upstream?._meta?.['io.modelcontextprotocol/serverInfo']?.name === 'officeroutines';
  let verified = receipt.success === true && !failed && identified && !!data;
  if (verified && entry.preview) {
    verified = data.preview === true && data.recipe === expected.name && data.officecli_calls === 0 && Array.isArray(data.targets)
      && data.targets.length === expected.files.length && data.targets.every((target, index) =>
        target.workbook === expected.files[index] && !target.output
        && target.rows === entry.preview_counts.rows && target.cells === entry.preview_counts.cells);
  }
  if (verified && entry.route === 'saved') {
    verified = data.officecli_calls > 0 && data.targets?.length === 1 && !!data.targets[0].output;
  }
  if (verified && entry.route === 'live') {
    verified = data.officecli_calls === 0 && data.targets?.length === 1 && data.targets[0].workbook === expected.workbook
      && data.targets[0].rows === 2 && data.targets[0].cells === 3 && !data.targets[0].output;
  }
  return { verified, receipt };
}
