# KKS Mod Cleaner - removes mods from mods\MyMods that no saved card uses (Koikatsu / Koikatsu Sunshine)
#
# What it does:
#   1. Finds the game folder (next to the script, via -GameDir, or with a folder picker).
#   2. Reads the GUID of every mod in mods\MyMods (manifest.xml inside the zipmod).
#   3. Scans all cards: UserData\chara, UserData\coordinate, UserData\Studio\scene.
#      A mod counts as used if a card references its GUID (ModID / ...GUID),
#      and for shader mods (MaterialEditor) if a card mentions a shader name from that mod.
#   4. Second, strict check: each candidate GUID is searched for anywhere inside every card.
#      Only mods missed by BOTH checks can be deleted; mods found by the second pass are listed as "disputed".
#      Shows the unused mods, duplicates and the total space the cleanup will free, then asks for confirmation.
#   5. Selected mods are deleted permanently (no Recycle Bin) to actually free disk space.
#      Before deleting, a list is saved to <game folder>\MyMods_deleted_<date>.txt so you can re-download them.
#
# Mods in any other mods folder (the repack's own mods) are never touched.
#
# Parameters:
#   -GameDir "E:\Koikatsu\BetterRepack"   game folder (otherwise detected automatically)
#   -Lang en|es|ru|ja|zh|ko               interface language (otherwise asked at start)
#   -DryRun                                only show the list, delete nothing
param([string]$GameDir = '', [string]$Lang = '', [switch]$DryRun)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8; [Console]::InputEncoding = [System.Text.Encoding]::UTF8 } catch { }
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Windows.Forms

# ---------- 0. language
$Msg = @{
en = @{
    game = 'Game: {0}'
    pick_dir = 'Select the game folder (the one that contains mods and UserData)...'
    dlg_desc = 'Koikatsu / Koikatsu Sunshine folder (with mods and UserData)'
    cancelled = 'Cancelled.'
    bad_dir = 'Folder "{0}" has no mods\MyMods or UserData.'
    reading_mods = 'Reading mods in MyMods...'
    mods_count = 'Mods in MyMods: {0}'
    cards_count = 'Cards and scenes: {0} - scanning...'
    pass2 = 'Second check: searching for {0} candidates anywhere inside the cards...'
    dups = 'Duplicates (same mod in several files, the game loads only one):'
    noguid = 'Files without manifest/GUID (not Sideloader mods, or broken) - NOT touched:'
    review = 'Disputed: the first check did not find them, but the second found the GUID inside a card - NOT deleted, check them yourself:'
    found_in = '  {0}  ->  found in {1}'
    none = 'No unused mods found (both checks). Everything in MyMods is used by your cards.'
    total0 = 'TOTAL: the cleanup will free 0 MB.'
    unused_hdr = 'Missed by BOTH checks (no card uses them): {0} mods, {1:N0} MB'
    total = 'TOTAL: the cleanup will free {1:N2} GB ({2:N0} MB) - unused mods: {0}'
    warn_later = 'Note: a mod you keep "for later" and have not used on any saved card yet will also be in this list.'
    dry = 'DryRun: nothing deleted.'
    what = 'What to do? (deletion is PERMANENT, no Recycle Bin)'
    optA = '  A - delete ALL mods in the list'
    optN = '  N - delete only the selected numbers (for example: 1,4,7-10)'
    optQ = '  Q - do nothing'
    choice = 'Your choice'
    numbers = 'Numbers separated by commas (for example: 1,4,7-10), Enter - cancel'
    nothing_done = 'Nothing done.'
    nothing_sel = 'Nothing selected.'
    confirm = 'Permanently delete {0} mods ({1:N0} MB)? Y - delete, any other key - cancel'
    nothing_del = 'Nothing deleted.'
    del_fail = '  could not delete {0} (is the game running?): {1}'
    deleted = 'Deleted mods: {0}, freed {1:N0} MB'
    report = 'List of deleted mods: {0}'
    restart = 'Restart the game to apply the changes.'
    keys = 'Keys:'
    dup_q = 'What to do with the duplicates?'
    dup_keyD = '  D - choose which file to delete, group by group'
    dup_keyK = '  K (or Enter) - keep everything as it is'
    dup_group = 'Group {0} of {1}: {2}'
    dup_newest = '  <- newest'
    dup_pick_keys = '  number - delete that file (several: 1,3)   K (or Enter) - keep this group as is   S - skip all remaining groups'
    dup_pick = 'Your choice for this group'
    dup_all = '  You cannot delete every file of a mod - at least one must stay. This group is kept as is.'
    dup_confirm = 'Permanently delete {0} duplicate files ({1:N1} MB)? Y - delete, any other key - cancel'
    dup_none_sel = 'No duplicates selected, everything is kept.'
    dup_deleted = 'Duplicates deleted: {0}, freed {1:N1} MB'
}
es = @{
    game = 'Juego: {0}'
    pick_dir = 'Selecciona la carpeta del juego (la que contiene mods y UserData)...'
    dlg_desc = 'Carpeta de Koikatsu / Koikatsu Sunshine (con mods y UserData)'
    cancelled = 'Cancelado.'
    bad_dir = 'La carpeta "{0}" no contiene mods\MyMods o UserData.'
    reading_mods = 'Leyendo los mods de MyMods...'
    mods_count = 'Mods en MyMods: {0}'
    cards_count = 'Tarjetas y escenas: {0} - analizando...'
    pass2 = 'Segunda comprobación: buscando {0} candidatos en todo el contenido de las tarjetas...'
    dups = 'Duplicados (el mismo mod en varios archivos, el juego solo carga uno):'
    noguid = 'Archivos sin manifest/GUID (no son mods de Sideloader o están dañados) - NO se tocan:'
    review = 'Dudosos: la primera comprobación no los encontró, pero la segunda encontró su GUID dentro de una tarjeta - NO se borran, revísalos tú:'
    found_in = '  {0}  ->  encontrado en {1}'
    none = 'No se encontraron mods sin usar (ambas comprobaciones). Todo lo que hay en MyMods lo usan tus tarjetas.'
    total0 = 'TOTAL: la limpieza liberará 0 MB.'
    unused_hdr = 'Ninguna de las DOS comprobaciones los encontró (ninguna tarjeta los usa): {0} mods, {1:N0} MB'
    total = 'TOTAL: la limpieza liberará {1:N2} GB ({2:N0} MB) - mods sin usar: {0}'
    warn_later = 'Ojo: un mod que guardas "para más tarde" y que aún no has usado en ninguna tarjeta guardada también aparece en esta lista.'
    dry = 'DryRun: no se borra nada.'
    what = '¿Qué hacer? (el borrado es PERMANENTE, sin Papelera de reciclaje)'
    optA = '  A - borrar TODOS los mods de la lista'
    optN = '  N - borrar solo los números elegidos (por ejemplo: 1,4,7-10)'
    optQ = '  Q - no hacer nada'
    choice = 'Tu elección'
    numbers = 'Números separados por comas (por ejemplo: 1,4,7-10), Enter - cancelar'
    nothing_done = 'No se ha hecho nada.'
    nothing_sel = 'No se ha elegido nada.'
    confirm = '¿Borrar permanentemente {0} mods ({1:N0} MB)? Y - borrar, cualquier otra tecla - cancelar'
    nothing_del = 'No se ha borrado nada.'
    del_fail = '  no se pudo borrar {0} (¿el juego está abierto?): {1}'
    deleted = 'Mods borrados: {0}, espacio liberado: {1:N0} MB'
    report = 'Lista de mods borrados: {0}'
    restart = 'Reinicia el juego para aplicar los cambios.'
    keys = 'Teclas:'
    dup_q = '¿Qué hacer con los duplicados?'
    dup_keyD = '  D - elegir qué archivo borrar, grupo por grupo'
    dup_keyK = '  K (o Enter) - dejarlo todo como está'
    dup_group = 'Grupo {0} de {1}: {2}'
    dup_newest = '  <- el más reciente'
    dup_pick_keys = '  número - borrar ese archivo (varios: 1,3)   K (o Enter) - dejar este grupo como está   S - saltar los grupos restantes'
    dup_pick = 'Tu elección para este grupo'
    dup_all = '  No puedes borrar todos los archivos de un mod: al menos uno debe quedarse. Este grupo se deja como está.'
    dup_confirm = '¿Borrar permanentemente {0} archivos duplicados ({1:N1} MB)? Y - borrar, cualquier otra tecla - cancelar'
    dup_none_sel = 'No se eligió ningún duplicado, todo se queda como está.'
    dup_deleted = 'Duplicados borrados: {0}, espacio liberado: {1:N1} MB'
}
ru = @{
    game = 'Игра: {0}'
    pick_dir = 'Выберите папку игры (ту, где лежат папки mods и UserData)...'
    dlg_desc = 'Папка Koikatsu / Koikatsu Sunshine (с папками mods и UserData)'
    cancelled = 'Отменено.'
    bad_dir = 'В папке "{0}" нет mods\MyMods или UserData.'
    reading_mods = 'Читаю моды в MyMods...'
    mods_count = 'Модов в MyMods: {0}'
    cards_count = 'Карточек и сцен: {0} - просматриваю...'
    pass2 = 'Вторая проверка: ищу {0} кандидатов по всему содержимому карточек...'
    dups = 'Дубли (один и тот же мод в нескольких файлах, игра грузит только один):'
    noguid = 'Файлы без manifest/GUID (не моды Sideloader или битые) - НЕ трогаю:'
    review = 'Спорные: первая проверка их не нашла, но вторая нашла GUID внутри карточки - НЕ удаляю, проверь сам:'
    found_in = '  {0}  ->  найден в {1}'
    none = 'Ненужных модов не найдено (обе проверки). Всё, что в MyMods, используется карточками.'
    total0 = 'ИТОГО: уборка освободит 0 МБ.'
    unused_hdr = 'Не нашли ОБЕ проверки (не использует ни одна карточка): {0} модов, {1:N0} МБ'
    total = 'ИТОГО: уборка освободит {1:N2} ГБ ({2:N0} МБ) - неиспользуемых модов: {0} шт.'
    warn_later = 'Внимание: мод, который ты держишь "на потом" и ещё не надевал ни на одну сохранённую карточку, тоже попадает в этот список.'
    dry = 'DryRun: ничего не удаляю.'
    what = 'Что сделать? (удаление НАСОВСЕМ, без корзины)'
    optA = '  A - удалить ВСЕ из списка'
    optN = '  N - удалить только выбранные номера (например: 1,4,7-10)'
    optQ = '  Q - ничего не делать'
    choice = 'Ваш выбор'
    numbers = 'Номера через запятую (например: 1,4,7-10), Enter - отмена'
    nothing_done = 'Ничего не сделано.'
    nothing_sel = 'Ничего не выбрано.'
    confirm = 'Удалить насовсем {0} модов ({1:N0} МБ)? Y - удалить, любая другая клавиша - отмена'
    nothing_del = 'Ничего не удалено.'
    del_fail = '  не удалось удалить {0} (игра запущена?): {1}'
    deleted = 'Удалено модов: {0}, освобождено {1:N0} МБ'
    report = 'Список удалённых: {0}'
    restart = 'Перезапусти игру, чтобы изменения подхватились.'
    keys = 'Клавиши:'
    dup_q = 'Что сделать с дублями?'
    dup_keyD = '  D - выбрать, какой файл удалить, по каждой группе'
    dup_keyK = '  K (или Enter) - оставить всё как есть'
    dup_group = 'Группа {0} из {1}: {2}'
    dup_newest = '  <- самый новый'
    dup_pick_keys = '  номер - удалить этот файл (несколько: 1,3)   K (или Enter) - оставить группу как есть   S - пропустить остальные группы'
    dup_pick = 'Ваш выбор для этой группы'
    dup_all = '  Нельзя удалить все файлы мода - хотя бы один должен остаться. Группа оставлена как есть.'
    dup_confirm = 'Удалить насовсем {0} файлов-дублей ({1:N1} МБ)? Y - удалить, любая другая клавиша - отмена'
    dup_none_sel = 'Дубли не выбраны, всё оставлено как есть.'
    dup_deleted = 'Удалено дублей: {0}, освобождено {1:N1} МБ'
}
ja = @{
    game = 'ゲーム: {0}'
    pick_dir = 'ゲームフォルダー（mods と UserData があるフォルダー）を選んでください...'
    dlg_desc = 'コイカツ / コイカツ！サンシャイン のフォルダー（mods と UserData を含む）'
    cancelled = 'キャンセルしました。'
    bad_dir = 'フォルダー "{0}" に mods\MyMods または UserData がありません。'
    reading_mods = 'MyMods の MOD を読み込んでいます...'
    mods_count = 'MyMods の MOD 数: {0}'
    cards_count = 'キャラカード・シーン: {0} 件 - スキャン中...'
    pass2 = '二次チェック: 候補 {0} 件をカードの全データから検索しています...'
    dups = '重複（同じ MOD が複数のファイルにあり、ゲームは1つだけ読み込みます）:'
    noguid = 'manifest/GUID のないファイル（Sideloader の MOD ではないか、破損しています）- 変更しません:'
    review = '要確認: 一次チェックでは見つかりませんでしたが、二次チェックでカード内に GUID が見つかりました - 削除しません。ご自身で確認してください:'
    found_in = '  {0}  ->  {1} で検出'
    none = '未使用の MOD は見つかりませんでした（両方のチェック）。MyMods の MOD はすべてカードで使われています。'
    total0 = '合計: 整理で空く容量は 0 MB です。'
    unused_hdr = '両方のチェックで見つからなかった（どのカードも使っていない）MOD: {0} 件、{1:N0} MB'
    total = '合計: 整理で {1:N2} GB（{2:N0} MB）空きます - 未使用の MOD: {0} 件'
    warn_later = '注意: 「後で使う」つもりで、まだ保存したカードに一度も使っていない MOD もこの一覧に入ります。'
    dry = 'DryRun: 何も削除しません。'
    what = 'どうしますか？（完全に削除され、ごみ箱には入りません）'
    optA = '  A - 一覧の MOD をすべて削除'
    optN = '  N - 選んだ番号だけ削除（例: 1,4,7-10）'
    optQ = '  Q - 何もしない'
    choice = '選択'
    numbers = '番号（カンマ区切り、例: 1,4,7-10）、Enter - キャンセル'
    nothing_done = '何もしませんでした。'
    nothing_sel = '何も選ばれていません。'
    confirm = '{0} 件の MOD（{1:N0} MB）を完全に削除しますか？ Y - 削除、その他のキー - キャンセル'
    nothing_del = '何も削除していません。'
    del_fail = '  {0} を削除できませんでした（ゲームが起動中では？）: {1}'
    deleted = '削除した MOD: {0} 件、空いた容量: {1:N0} MB'
    report = '削除した MOD の一覧: {0}'
    restart = '変更を反映するにはゲームを再起動してください。'
    keys = 'キー:'
    dup_q = '重複をどうしますか？'
    dup_keyD = '  D - グループごとに削除するファイルを選ぶ'
    dup_keyK = '  K（または Enter）- すべてそのままにする'
    dup_group = 'グループ {0} / {1}: {2}'
    dup_newest = '  <- 最新'
    dup_pick_keys = '  番号 - そのファイルを削除（複数: 1,3）   K（または Enter）- このグループはそのまま   S - 残りのグループをスキップ'
    dup_pick = 'このグループの選択'
    dup_all = '  MOD のファイルをすべて削除することはできません。少なくとも1つは残す必要があります。このグループはそのままにします。'
    dup_confirm = '重複ファイル {0} 件（{1:N1} MB）を完全に削除しますか？ Y - 削除、その他のキー - キャンセル'
    dup_none_sel = '重複は選ばれませんでした。すべてそのままです。'
    dup_deleted = '削除した重複ファイル: {0} 件、空いた容量: {1:N1} MB'
}
zh = @{
    game = '游戏: {0}'
    pick_dir = '请选择游戏文件夹（包含 mods 和 UserData 的文件夹）...'
    dlg_desc = 'Koikatsu / Koikatsu Sunshine 文件夹（包含 mods 和 UserData）'
    cancelled = '已取消。'
    bad_dir = '文件夹 "{0}" 中没有 mods\MyMods 或 UserData。'
    reading_mods = '正在读取 MyMods 中的 MOD...'
    mods_count = 'MyMods 中的 MOD: {0} 个'
    cards_count = '角色卡和场景: {0} 个 - 正在扫描...'
    pass2 = '第二轮检查: 正在所有角色卡的全部内容中查找 {0} 个候选 MOD...'
    dups = '重复（同一个 MOD 有多个文件，游戏只加载其中一个）:'
    noguid = '没有 manifest/GUID 的文件（不是 Sideloader MOD 或已损坏）- 不处理:'
    review = '存疑: 第一轮检查没有找到，但第二轮在角色卡中找到了 GUID - 不删除，请自行确认:'
    found_in = '  {0}  ->  在 {1} 中找到'
    none = '没有找到未使用的 MOD（两轮检查）。MyMods 中的所有 MOD 都有角色卡在使用。'
    total0 = '合计: 清理将释放 0 MB。'
    unused_hdr = '两轮检查都没有找到（没有任何角色卡使用）: {0} 个 MOD，{1:N0} MB'
    total = '合计: 清理将释放 {1:N2} GB（{2:N0} MB）- 未使用的 MOD: {0} 个'
    warn_later = '注意: 你「留着以后用」、还没有用在任何已保存角色卡上的 MOD 也会出现在这个列表中。'
    dry = 'DryRun: 不删除任何文件。'
    what = '要怎么做？（永久删除，不进入回收站）'
    optA = '  A - 删除列表中的全部 MOD'
    optN = '  N - 只删除选定的编号（例如: 1,4,7-10）'
    optQ = '  Q - 什么都不做'
    choice = '你的选择'
    numbers = '编号，用逗号分隔（例如: 1,4,7-10），Enter - 取消'
    nothing_done = '未执行任何操作。'
    nothing_sel = '没有选择任何项目。'
    confirm = '永久删除 {0} 个 MOD（{1:N0} MB）？Y - 删除，其他任意键 - 取消'
    nothing_del = '没有删除任何文件。'
    del_fail = '  无法删除 {0}（游戏是否正在运行？）: {1}'
    deleted = '已删除 MOD: {0} 个，释放 {1:N0} MB'
    report = '已删除 MOD 列表: {0}'
    restart = '请重新启动游戏以应用更改。'
    keys = '按键:'
    dup_q = '如何处理重复的 MOD？'
    dup_keyD = '  D - 逐组选择要删除的文件'
    dup_keyK = '  K（或 Enter）- 全部保持不变'
    dup_group = '第 {0} 组，共 {1} 组: {2}'
    dup_newest = '  <- 最新'
    dup_pick_keys = '  编号 - 删除该文件（多个: 1,3）   K（或 Enter）- 本组保持不变   S - 跳过剩余的组'
    dup_pick = '本组的选择'
    dup_all = '  不能删除一个 MOD 的所有文件，至少要保留一个。本组保持不变。'
    dup_confirm = '永久删除 {0} 个重复文件（{1:N1} MB）？Y - 删除，其他任意键 - 取消'
    dup_none_sel = '没有选择重复文件，全部保持不变。'
    dup_deleted = '已删除重复文件: {0} 个，释放 {1:N1} MB'
}
ko = @{
    game = '게임: {0}'
    pick_dir = '게임 폴더(mods와 UserData가 있는 폴더)를 선택하세요...'
    dlg_desc = '코이카츠 / 코이카츠 선샤인 폴더(mods와 UserData 포함)'
    cancelled = '취소했습니다.'
    bad_dir = '"{0}" 폴더에 mods\MyMods 또는 UserData가 없습니다.'
    reading_mods = 'MyMods의 모드를 읽는 중...'
    mods_count = 'MyMods의 모드: {0}개'
    cards_count = '캐릭터 카드와 씬: {0}개 - 검사 중...'
    pass2 = '2차 검사: 후보 {0}개를 카드 전체 내용에서 찾는 중...'
    dups = '중복(같은 모드가 여러 파일에 있음, 게임은 하나만 불러옴):'
    noguid = 'manifest/GUID가 없는 파일(Sideloader 모드가 아니거나 손상됨) - 건드리지 않음:'
    review = '확인 필요: 1차 검사에서는 찾지 못했지만 2차 검사에서 카드 안에 GUID가 있음 - 삭제하지 않음, 직접 확인하세요:'
    found_in = '  {0}  ->  {1}에서 발견'
    none = '사용하지 않는 모드가 없습니다(두 검사 모두). MyMods의 모든 모드를 카드가 사용하고 있습니다.'
    total0 = '합계: 정리로 확보되는 공간은 0 MB입니다.'
    unused_hdr = '두 검사 모두에서 찾지 못함(어떤 카드도 사용하지 않음): 모드 {0}개, {1:N0} MB'
    total = '합계: 정리로 {1:N2} GB({2:N0} MB)가 확보됩니다 - 사용하지 않는 모드: {0}개'
    warn_later = '주의: "나중에 쓰려고" 두고 아직 저장된 카드에 한 번도 쓰지 않은 모드도 이 목록에 들어갑니다.'
    dry = 'DryRun: 아무것도 삭제하지 않습니다.'
    what = '어떻게 할까요? (영구 삭제, 휴지통 없음)'
    optA = '  A - 목록의 모드 전부 삭제'
    optN = '  N - 선택한 번호만 삭제(예: 1,4,7-10)'
    optQ = '  Q - 아무것도 하지 않음'
    choice = '선택'
    numbers = '번호(쉼표로 구분, 예: 1,4,7-10), Enter - 취소'
    nothing_done = '아무것도 하지 않았습니다.'
    nothing_sel = '선택한 항목이 없습니다.'
    confirm = '모드 {0}개({1:N0} MB)를 영구 삭제할까요? Y - 삭제, 다른 키 - 취소'
    nothing_del = '아무것도 삭제하지 않았습니다.'
    del_fail = '  {0}을(를) 삭제할 수 없습니다(게임이 실행 중인가요?): {1}'
    deleted = '삭제한 모드: {0}개, 확보한 공간: {1:N0} MB'
    report = '삭제한 모드 목록: {0}'
    restart = '변경 사항을 적용하려면 게임을 다시 시작하세요.'
    keys = '키:'
    dup_q = '중복을 어떻게 할까요?'
    dup_keyD = '  D - 그룹별로 삭제할 파일 선택'
    dup_keyK = '  K(또는 Enter) - 모두 그대로 두기'
    dup_group = '그룹 {0}/{1}: {2}'
    dup_newest = '  <- 최신'
    dup_pick_keys = '  번호 - 해당 파일 삭제(여러 개: 1,3)   K(또는 Enter) - 이 그룹은 그대로   S - 남은 그룹 건너뛰기'
    dup_pick = '이 그룹에 대한 선택'
    dup_all = '  모드의 모든 파일을 삭제할 수는 없습니다. 최소 하나는 남아야 합니다. 이 그룹은 그대로 둡니다.'
    dup_confirm = '중복 파일 {0}개({1:N1} MB)를 영구 삭제할까요? Y - 삭제, 다른 키 - 취소'
    dup_none_sel = '선택한 중복 파일이 없어 모두 그대로 둡니다.'
    dup_deleted = '삭제한 중복 파일: {0}개, 확보한 공간: {1:N1} MB'
}
}
$langOrder = 'en', 'es', 'ru', 'ja', 'zh', 'ko'
$langNames = @{ en = 'English'; es = 'Español'; ru = 'Русский'; ja = '日本語'; zh = '中文'; ko = '한국어' }

$Lang = $Lang.Trim().ToLower()
if (-not $Msg.ContainsKey($Lang)) {
    $sys = [System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName
    if (-not $Msg.ContainsKey($sys)) { $sys = 'en' }
    Write-Host 'Language / Idioma / Язык / 言語 / 语言 / 언어:'
    for ($n = 0; $n -lt $langOrder.Count; $n++) { Write-Host ("  {0} - {1}" -f ($n + 1), $langNames[$langOrder[$n]]) }
    $a = (Read-Host ("1-6 (Enter = {0})" -f $langNames[$sys])).Trim()
    if ($a -match '^[1-6]$') { $Lang = $langOrder[[int]$a - 1] } else { $Lang = $sys }
    Write-Host ''
}
function T([string]$key) {
    $s = $Msg[$Lang][$key]; if (-not $s) { $s = $Msg['en'][$key] }
    if ($args.Count) { return ($s -f $args) } else { return $s }
}

function Test-GameDir([string]$d) {
    if (-not $d) { return $false }
    return (Test-Path -LiteralPath (Join-Path $d 'mods\MyMods')) -and (Test-Path -LiteralPath (Join-Path $d 'UserData'))
}

# ---------- 1. game folder
if (-not (Test-GameDir $GameDir)) {
    $here = Split-Path -Parent $MyInvocation.MyCommand.Path
    foreach ($cand in @($here, (Split-Path -Parent $here))) { if (Test-GameDir $cand) { $GameDir = $cand; break } }
}
if (-not (Test-GameDir $GameDir)) {
    Write-Host (T 'pick_dir')
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = (T 'dlg_desc')
    if ($dlg.ShowDialog() -ne 'OK') { Write-Host (T 'cancelled'); exit 1 }
    $GameDir = $dlg.SelectedPath
}
if (-not (Test-GameDir $GameDir)) { Write-Host (T 'bad_dir' $GameDir) -ForegroundColor Red; exit 1 }
$GameDir = (Resolve-Path -LiteralPath $GameDir).Path
$myMods = Join-Path $GameDir 'mods\MyMods'
Write-Host (T 'game' $GameDir)

# ---------- 2. mods in MyMods
$code = @'
using System; using System.Collections.Generic; using System.Text;
public static class KkCardScan {
    // every msgpack string right after a key ending in "GUID" or equal to "ModID"
    public static HashSet<string> Guids(byte[] d) {
        var res = new HashSet<string>();
        for (int i = 0; i + 6 < d.Length; i++) {
            int p;
            if (d[i] == (byte)'G' && d[i+1] == (byte)'U' && d[i+2] == (byte)'I' && d[i+3] == (byte)'D') p = i + 4;
            else if (d[i] == (byte)'M' && d[i+1] == (byte)'o' && d[i+2] == (byte)'d' && d[i+3] == (byte)'I' && d[i+4] == (byte)'D') p = i + 5;
            else continue;
            int n = -1; byte b = d[p];
            if (b >= 0xA0 && b <= 0xBF) { n = b - 0xA0; p += 1; }
            else if (b == 0xD9 && p + 1 < d.Length) { n = d[p+1]; p += 2; }
            if (n <= 0 || p + n > d.Length) continue;
            res.Add(Encoding.UTF8.GetString(d, p, n));
        }
        return res;
    }
}
'@
Add-Type -TypeDefinition $code

Write-Host (T 'reading_mods')
$mods = @()
foreach ($f in Get-ChildItem -LiteralPath $myMods -File | Where-Object { $_.Extension -in '.zipmod', '.zip' }) {
    $guid = $null; $ver = ''; $shaders = @()
    try {
        $z = [System.IO.Compression.ZipFile]::OpenRead($f.FullName)
        $e = $z.Entries | Where-Object { $_.FullName -ieq 'manifest.xml' } | Select-Object -First 1
        if ($e) {
            $sr = New-Object System.IO.StreamReader($e.Open()); $txt = $sr.ReadToEnd(); $sr.Close()
            if ($txt -match '<guid>\s*([^<]+?)\s*</guid>') { $guid = $Matches[1] }
            if ($txt -match '<version>\s*([^<]+?)\s*</version>') { $ver = $Matches[1] }
            # shader packs for MaterialEditor: <MaterialEditor><Shader Name="xukmi/SkinPlus" AssetBundle=... /></MaterialEditor>
            $shaders = [regex]::Matches($txt, '<Shader\s+(?:Shader)?Name\s*=\s*"([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
        }
        $z.Dispose()
    } catch { }
    $mods += [pscustomobject]@{ File = $f; Guid = $guid; Version = $ver; Shaders = @($shaders) }
}
Write-Host (T 'mods_count' $mods.Count)

# ---------- 3. cards
$cards = @()
foreach ($d in 'UserData\chara', 'UserData\coordinate', 'UserData\Studio\scene') {
    $p = Join-Path $GameDir $d
    if (Test-Path -LiteralPath $p) { $cards += Get-ChildItem -LiteralPath $p -Recurse -File -Filter *.png }
}
Write-Host (T 'cards_count' $cards.Count)
$allShaders = @($mods | ForEach-Object { $_.Shaders } | Sort-Object -Unique)
$usedGuids = New-Object 'System.Collections.Generic.HashSet[string]'
$usedShaders = New-Object 'System.Collections.Generic.HashSet[string]'
$enc = [System.Text.Encoding]::GetEncoding(28591)
$k = 0
foreach ($c in $cards) {
    $k++; if ($k % 50 -eq 0) { Write-Host "  $k / $($cards.Count)" }
    $bytes = [System.IO.File]::ReadAllBytes($c.FullName)
    foreach ($g in [KkCardScan]::Guids($bytes)) { [void]$usedGuids.Add($g) }
    if ($allShaders.Count) {
        $s = $enc.GetString($bytes)
        foreach ($sh in $allShaders) {
            if (-not $usedShaders.Contains($sh) -and $s.IndexOf($sh, [System.StringComparison]::Ordinal) -ge 0) { [void]$usedShaders.Add($sh) }
        }
    }
}

# ---------- 4. result
$unused = @(); $noguid = @()
foreach ($m in $mods) {
    if (-not $m.Guid) { $noguid += $m; continue }
    $byShader = @($m.Shaders | Where-Object { $usedShaders.Contains($_) }).Count -gt 0
    if (-not $usedGuids.Contains($m.Guid) -and -not $byShader) { $unused += $m }
}
# ---------- 4b. second, strict check of the candidates: the GUID is searched for ANYWHERE in each card (not only after ModID/GUID).
# A mod found anywhere is not deleted; it is listed as disputed together with the card it was found in.
$review = @()
if ($unused) {
    Write-Host (T 'pass2' $unused.Count)
    $pats = @{}
    foreach ($m in $unused) { $pats[$m.File.FullName] = $enc.GetString([System.Text.Encoding]::UTF8.GetBytes($m.Guid)) }
    $hitIn = @{}
    $k = 0
    foreach ($c in $cards) {
        $k++; if ($k % 100 -eq 0) { Write-Host "  $k / $($cards.Count)" }
        $s = $enc.GetString([System.IO.File]::ReadAllBytes($c.FullName))
        foreach ($m in $unused) {
            if ($hitIn.ContainsKey($m.File.FullName)) { continue }
            if ($s.IndexOf($pats[$m.File.FullName], [System.StringComparison]::Ordinal) -ge 0) {
                $hitIn[$m.File.FullName] = $c.FullName.Substring($GameDir.Length + 1)
            }
        }
    }
    $review = @($unused | Where-Object { $hitIn.ContainsKey($_.File.FullName) } | ForEach-Object {
        $_ | Add-Member -NotePropertyName FoundIn -NotePropertyValue $hitIn[$_.File.FullName] -PassThru })
    $unused = @($unused | Where-Object { -not $hitIn.ContainsKey($_.File.FullName) })
}
$dups = $mods | Where-Object { $_.Guid } | Group-Object Guid | Where-Object Count -gt 1

Write-Host ''
if ($dups) {
    Write-Host (T 'dups') -ForegroundColor Yellow
    foreach ($g in $dups) { Write-Host "  $($g.Name):"; foreach ($m in $g.Group) { Write-Host ("     {0}  (v{1}, {2:yyyy-MM-dd})" -f $m.File.Name, $m.Version, $m.File.LastWriteTime) } }
    Write-Host ''
    if (-not $DryRun) {
        Write-Host (T 'dup_q')
        Write-Host (T 'keys')
        Write-Host (T 'dup_keyD')
        Write-Host (T 'dup_keyK')
        $dAns = (Read-Host (T 'choice')).Trim().ToUpper()
        if ($dAns -eq 'D') {
            $dupSel = @(); $gi = 0; $groups = @($dups)
            foreach ($g in $groups) {
                $gi++
                $files = @($g.Group | Sort-Object { $_.File.LastWriteTime })
                $newest = $null
                if ($files[-1].File.LastWriteTime -gt $files[-2].File.LastWriteTime) { $newest = $files[-1] }
                Write-Host ''
                Write-Host (T 'dup_group' $gi $groups.Count $g.Name) -ForegroundColor Yellow
                for ($x = 0; $x -lt $files.Count; $x++) {
                    $m = $files[$x]; $mark = ''; if ($m -eq $newest) { $mark = (T 'dup_newest') }
                    Write-Host ("    {0}. {1}  (v{2}, {3:yyyy-MM-dd}, {4:N1} MB){5}" -f ($x + 1), $m.File.Name, $m.Version, $m.File.LastWriteTime, ($m.File.Length / 1MB), $mark)
                }
                Write-Host (T 'keys')
                Write-Host (T 'dup_pick_keys')
                $a = (Read-Host (T 'dup_pick')).Trim().ToUpper()
                if ($a -eq 'S') { break }
                if ($a -eq '' -or $a -eq 'K') { continue }
                $pick = @()
                foreach ($n in $a.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' }) {
                    $ix = [int]$n - 1; if ($ix -ge 0 -and $ix -lt $files.Count -and $pick -notcontains $files[$ix]) { $pick += $files[$ix] }
                }
                if ($pick.Count -ge $files.Count) { Write-Host (T 'dup_all') -ForegroundColor Red; continue }
                $dupSel += $pick
            }
            Write-Host ''
            if (-not $dupSel) { Write-Host (T 'dup_none_sel') }
            else {
                $dMB = ($dupSel | ForEach-Object { $_.File.Length } | Measure-Object -Sum).Sum / 1MB
                foreach ($m in $dupSel) { Write-Host ("  - {0}" -f $m.File.Name) }
                $ok = (Read-Host (T 'dup_confirm' $dupSel.Count $dMB)).Trim().ToUpper()
                if ($ok -ne 'Y') { Write-Host (T 'nothing_del') }
                else {
                    $dReport = Join-Path $GameDir ("MyMods_deleted_duplicates_{0:yyyyMMdd_HHmmss}.txt" -f (Get-Date))
                    $dupSel | ForEach-Object { "{0}`t{1}" -f $_.File.Name, $_.Guid } | Out-File -Encoding utf8 $dReport
                    $dDel = 0; $dFreed = 0
                    foreach ($m in $dupSel) {
                        try { $len = $m.File.Length; Remove-Item -LiteralPath $m.File.FullName -Force; $dDel++; $dFreed += $len }
                        catch { Write-Host (T 'del_fail' $m.File.Name $_.Exception.Message) -ForegroundColor Red }
                    }
                    Write-Host (T 'dup_deleted' $dDel ($dFreed / 1MB)) -ForegroundColor Green
                    Write-Host (T 'report' $dReport)
                    # files that are gone must not show up in the unused / disputed lists below
                    $unused = @($unused | Where-Object { Test-Path -LiteralPath $_.File.FullName })
                    $review = @($review | Where-Object { Test-Path -LiteralPath $_.File.FullName })
                }
            }
        }
    }
    Write-Host ''
}
if ($noguid) {
    Write-Host (T 'noguid') -ForegroundColor Yellow
    $noguid | ForEach-Object { Write-Host "  $($_.File.Name)" }
    Write-Host ''
}
if ($review) {
    Write-Host (T 'review') -ForegroundColor Yellow
    foreach ($m in $review) { Write-Host (T 'found_in' $m.File.Name $m.FoundIn) }
    Write-Host ''
}
if (-not $unused) { Write-Host (T 'none') -ForegroundColor Green; Write-Host (T 'total0') -ForegroundColor Cyan; exit 0 }

$total = ($unused | ForEach-Object { $_.File.Length } | Measure-Object -Sum).Sum
Write-Host (T 'unused_hdr' $unused.Count ($total / 1MB)) -ForegroundColor Cyan
$i = 0
foreach ($m in $unused | Sort-Object { $_.File.Length } -Descending) {
    $i++; Write-Host ("  {0,3}. {1,7:N1} MB  {2}" -f $i, ($m.File.Length / 1MB), $m.File.Name)
}
Write-Host ''
Write-Host '==============================================================' -ForegroundColor Cyan
Write-Host ('  ' + (T 'total' $unused.Count ($total / 1GB) ($total / 1MB))) -ForegroundColor Cyan
Write-Host '==============================================================' -ForegroundColor Cyan
Write-Host ''
Write-Host (T 'warn_later')
if ($DryRun) { Write-Host (T 'dry'); exit 0 }

Write-Host ''
Write-Host (T 'what')
Write-Host (T 'keys')
Write-Host (T 'optA')
Write-Host (T 'optN')
Write-Host (T 'optQ')
$ans = (Read-Host (T 'choice')).Trim().ToUpper()
$sel = @()
if ($ans -eq 'A') { $sel = $unused | Sort-Object { $_.File.Length } -Descending }
elseif ($ans -eq 'N') {
    $sorted = @($unused | Sort-Object { $_.File.Length } -Descending)
    $nums = (Read-Host (T 'numbers')).Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }
    foreach ($n in $nums) {
        if ($n -match '^(\d+)-(\d+)$') { foreach ($x in [int]$Matches[1]..[int]$Matches[2]) { if ($x -ge 1 -and $x -le $sorted.Count) { $sel += $sorted[$x - 1] } } }
        elseif ($n -match '^\d+$' -and [int]$n -ge 1 -and [int]$n -le $sorted.Count) { $sel += $sorted[[int]$n - 1] }
    }
}
else { Write-Host (T 'nothing_done'); exit 0 }
if (-not $sel) { Write-Host (T 'nothing_sel'); exit 0 }

$selMB = ($sel | ForEach-Object { $_.File.Length } | Measure-Object -Sum).Sum / 1MB
$ok = (Read-Host (T 'confirm' $sel.Count $selMB)).Trim().ToUpper()
if ($ok -ne 'Y') { Write-Host (T 'nothing_del'); exit 0 }

$report = Join-Path $GameDir ("MyMods_deleted_{0:yyyyMMdd_HHmmss}.txt" -f (Get-Date))
$sel | ForEach-Object { "{0}`t{1}" -f $_.File.Name, $_.Guid } | Out-File -Encoding utf8 $report
$deleted = 0; $freed = 0
foreach ($m in $sel) {
    try { $len = $m.File.Length; Remove-Item -LiteralPath $m.File.FullName -Force; $deleted++; $freed += $len }
    catch { Write-Host (T 'del_fail' $m.File.Name $_.Exception.Message) -ForegroundColor Red }
}
Write-Host ''
Write-Host (T 'deleted' $deleted ($freed / 1MB)) -ForegroundColor Green
Write-Host (T 'report' $report)
Write-Host (T 'restart')
