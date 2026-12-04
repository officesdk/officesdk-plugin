async function openWorkBuddyFile(sessionId, documentId, focus) {
  let target = {name:'office_editor_view', arguments:{document:documentId}};
  if (sessionId) {
    const route = await call('tools/call', {
      name:'office_workspace_tabs',
      arguments:{session:sessionId, document:documentId, action:'target'}
    });
    if (route.isError) throw Error(route.content?.[0]?.text || 'File tab unavailable');
    if (route._meta?.target) target = route._meta.target;
  }
  const result = await call('tools/call', {
    name:target.name, arguments:{...target.arguments, focus},
    _meta:{workbuddy:{ui:{launchSurface:'panel'}}}
  });
  if (result.isError) throw Error(result.content?.[0]?.text || 'File unavailable');
  if (!result._meta?.['workbuddy.ai/artifact']?.stableId) throw Error('WorkBuddy did not confirm opening the file.');
}
