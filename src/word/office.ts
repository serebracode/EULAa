export async function ready(): Promise<void> {
  if (typeof Office === "undefined")
    throw new Error("Откройте панель в Microsoft Word");
  const info = await Office.onReady();
  if (
    info.host !== Office.HostType.Word ||
    !Office.context.requirements.isSetSupported("WordApi", "1.3")
  )
    throw new Error("Требуется Word с WordApi 1.3");
}
export async function insertDocx(base64: string): Promise<void> {
  await ready();
  // Never replace the current document. Insert at the user's selection.
  await Word.run(async (context) => {
    context.document
      .getSelection()
      .insertFileFromBase64(base64, Word.InsertLocation.before);
    await context.sync();
  });
}
export async function captureDocx(): Promise<string> {
  await ready();
  const file = await new Promise<Office.File>((resolve, reject) =>
    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 65536 },
      (r) =>
        r.status === Office.AsyncResultStatus.Succeeded
          ? resolve(r.value)
          : reject(new Error(r.error.message)),
    ),
  );
  try {
    const chunks: string[] = [];
    for (let i = 0; i < file.sliceCount; i++) {
      const slice = await new Promise<Office.Slice>((resolve, reject) =>
        file.getSliceAsync(i, (r) =>
          r.status === Office.AsyncResultStatus.Succeeded
            ? resolve(r.value)
            : reject(new Error(r.error.message)),
        ),
      );
      chunks.push(String.fromCharCode(...slice.data));
    }
    return btoa(chunks.join(""));
  } finally {
    await new Promise<void>((resolve, reject) =>
      file.closeAsync((r) =>
        r.status === Office.AsyncResultStatus.Succeeded
          ? resolve()
          : reject(new Error(r.error.message)),
      ),
    );
  }
}
