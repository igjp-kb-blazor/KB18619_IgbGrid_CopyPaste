// グリッドIDをキーに状態を管理する
const gridInstances = new Map();

const getInstance = (gridId) => {
    let instance = gridInstances.get(gridId);
    if (!instance) {
        instance = { dotNetHelper: null, textArea: null, container: null };
        gridInstances.set(gridId, instance);
    }
    return instance;
};

// グリッド本体は貼り付け時に書式付きテキスト(Excelのタブ区切りデータ等)を
// 自前で解釈してくれないため、画面外に隠したtextareaにフォーカスを移してから
// 貼り付けさせ、ブラウザ標準のpasteイベントでクリップボードの生データを取得する
const getTextArea = (gridId) => {
    const instance = getInstance(gridId);
    if (!instance.textArea) {
        const div = document.createElement("div");
        div.style.position = "fixed";
        document.body.appendChild(div);
        const txtArea = document.createElement("textarea");
        const style = txtArea.style;
        style.opacity = "0";
        style.height = "0px";
        style.width = "0px";
        style.overflow = "hidden";
        div.appendChild(txtArea);

        txtArea.addEventListener("paste", (eventArgs) => { onPaste(eventArgs, gridId); });

        instance.container = div;
        instance.textArea = txtArea;
    }
    return instance.textArea;
};

// グリッド上でCtrl+V(またはShift+Insert / Cmd+V)が押された瞬間に、
// 隠しtextareaへフォーカスを移してから実際の貼り付けを行わせるためのハンドラ
const onWebGridPasteFromExcelKeyDown = (eventArgs, gridId) => {
    const ctrl = eventArgs.ctrlKey;
    const key = eventArgs.keyCode;
    // Ctrl+V、Shift+Insert、Cmd+Vのいずれか
    if ((ctrl || eventArgs.metaKey) && key === 86 || eventArgs.shiftKey && key === 45) {
        getTextArea(gridId).focus();
    }
};

const onPaste = (eventArgs, gridId) => {
    eventArgs.preventDefault();
    const data = eventArgs.clipboardData.getData("text/plain");

    // クリップボードデータを処理する
    const processedData = processData(data);
    updateRecords(processedData, gridId);
};

// Excel等からコピーした値は行が"\n"、列が"\t"区切りのテキストになる
// また末尾に改行だけの空行が付いてくることが多いので、それを取り除く
const processData = (data) => {
    const pasteData = data.split("\n").map(row => row.split("\t"));

    // 最終行がダミー行(空行)の場合は取り除く
    const lastRow = pasteData[pasteData.length - 1];
    if (lastRow.length === 1 && lastRow[0] === "") {
        pasteData.pop();
    }
    // ペースト内容が完全に空だった場合も取り除く
    if (pasteData.length === 1 &&
        pasteData[0].length === 1 &&
        (pasteData[0][0] === "" || pasteData[0][0] === "\r")) {
        pasteData.pop();
    }

    // "\r\n"を"\n"だけで分割しているため、各行末のセルに"\r"が残る。それを除去する
    pasteData.forEach(row => {
        const lastIndex = row.length - 1;

        if (typeof row[lastIndex] === 'string') {
            row[lastIndex] = row[lastIndex].replace(/\r$/, '');
        }
    });
    return pasteData;
};

const updateRecords = (processedData, gridId) => {
    const grid = document.querySelector("#" + gridId);
    const cell = grid.selectedCells[0];
    const pk = grid.primaryKey;
    // アクティブセルが無い(列全体選択のみ等)場合は貼り付け開始位置が特定できないため何もしない
    if (!cell) { return; }
    const rowIndex = cell.row.index;
    const columns = grid.visibleColumns;
    const cellIndex = grid.visibleColumns.indexOf(cell.column);
    let index = 0;
    const updatedRecs = [];
    for (const curentDataRow of processedData) {
        const dataRec = grid.data[rowIndex + index];
        // 既存データの範囲を超えてペーストした行は、行追加を実装していないため無視する
        if (!dataRec) {
            continue;
        }

        const rowData = {};
        const rowPkValue = dataRec[pk];
        rowData[pk] = rowPkValue;
        for (let j = 0; j < columns.length; j++) {
            let currentCell;
            // 選択セルより左側の列は既存値をそのまま残し、選択セル以降にのみ貼り付けたデータを詰める
            if (j >= cellIndex) {
                currentCell = curentDataRow.shift();
            }
            const colKey = columns[j].field;
            rowData[colKey] = currentCell ?? dataRec[colKey];
        }

        grid.updateRow(rowData, rowPkValue);
        updatedRecs.push(rowData);
        index++;
    }
    // 更新後の値をそのまま.NET側に渡す
    getInstance(gridId).dotNetHelper?.invokeMethodAsync('SyncData', updatedRecs);
};

// JSモジュールの読み込み完了時点ではグリッドのカスタム要素がまだDOMに
// 描画されていないことがあるため、一定間隔でポーリングして待つ
const getGridElement = (selector) => {
    return new Promise((resolve, reject) => {
        const gridEle = document.querySelector(selector);
        if (gridEle !== null) {
            resolve(gridEle);
        }
        else {
            let counter = 0;
            const timerId = setInterval(() => {
                counter++;
                const gridEle = document.querySelector(selector);
                if (gridEle !== null) {
                    clearInterval(timerId);
                    resolve(gridEle);
                }
                else if (counter > (5000 / 10)) {
                    clearInterval(timerId);
                    reject();
                }
            }, 10)
        }
    });
};

export const initGrid = (id) => {
    getTextArea(id); // このグリッド用のインスタンスと隠しtextareaを確実に用意する
    getGridElement("#" + id).then((grid) => {
        grid.addEventListener("keydown", (eventArgs) => onWebGridPasteFromExcelKeyDown(eventArgs, id));
    }).catch(() => {
        console.warn(`Component.razor.js: grid element "#${id}" was not found within the timeout; paste support was not initialized.`);
    });
};

export const setDotNetHelper = (id, value) => { getInstance(id).dotNetHelper = value; };

// コンポーネント破棄時に.NET側から呼ばれる。該当グリッドの状態を完全に破棄し、
// 隠しtextareaもDOMから取り除くことで、再マウントを繰り返してもMapが肥大化しないようにする
export const clearDotNetHelper = (id) => {
    const instance = gridInstances.get(id);
    if (!instance) {
        return;
    }
    instance.dotNetHelper = null;
    instance.container?.remove();
    gridInstances.delete(id);
};