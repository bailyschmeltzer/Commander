async function reportBackup({ url, secret, runId }, send = fetch) {
  const endpoint = new URL(url);
  if (endpoint.protocol !== 'https:' || endpoint.username || endpoint.password
    || endpoint.pathname !== '/api/backup-status/report' || endpoint.search || endpoint.hash) {
    throw new Error('Backup status URL must be an HTTPS report endpoint without credentials or a query.');
  }
  if (typeof secret !== 'string' || secret.length < 32 || !/^[0-9]{1,30}$/.test(runId || '')) {
    throw new Error('Backup status secret or GitHub run ID is invalid.');
  }
  const response = await send(endpoint, {
    method: 'POST',
    headers: { Authorization: `Bearer ${secret}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ runId }),
    redirect: 'error',
  });
  if (!response.ok) throw new Error(`Backup status report failed (HTTP ${response.status}).`);
}

if (require.main === module) {
  reportBackup({
    url: process.env.D1_BACKUP_REPORT_URL,
    secret: process.env.BACKUP_STATUS_SECRET,
    runId: process.env.GITHUB_RUN_ID,
  }).catch((error) => {
    console.error(error.message);
    process.exitCode = 1;
  });
}

module.exports = { reportBackup };
