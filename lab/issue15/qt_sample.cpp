// Application with every kind of element, of property and of model data that the Qt servers of injectlib handle.
#include <QtGlobal>
#include <QAction>
#include <QApplication>
#include <QCheckBox>
#include <QColor>
#include <QComboBox>
#include <QDateTimeEdit>
#include <QDoubleSpinBox>
#include <QGraphicsProxyWidget>
#include <QGraphicsScene>
#include <QGraphicsSimpleTextItem>
#include <QGraphicsTextItem>
#include <QGraphicsView>
#include <QGroupBox>
#include <QHBoxLayout>
#include <QJsonArray>
#include <QJsonObject>
#include <QJsonValue>
#include <QKeySequence>
#include <QLabel>
#include <QLineEdit>
#include <QListView>
#include <QMainWindow>
#include <QMenuBar>
#include <QPlainTextEdit>
#include <QProgressBar>
#include <QPushButton>
#include <QRadioButton>
#include <QScrollBar>
#include <QSlider>
#include <QSpinBox>
#include <QStandardItemModel>
#include <QTabBar>
#include <QTabWidget>
#include <QTableView>
#include <QTextEdit>
#include <QTreeView>
#include <QUrl>
#include <QUuid>
#include <QVBoxLayout>
#ifndef WITHOUT_QUICK
#include <QQmlComponent>
#include <QQmlEngine>
#include <QQuickItem>
#include <QQuickView>
#endif
#include <cstdio>

struct Custom {
    int a = 1;
    bool operator==(const Custom& other) const { return a == other.a; }
    bool operator!=(const Custom& other) const { return a != other.a; }
};
Q_DECLARE_METATYPE(Custom)

// One property of each type: the server converts the values that it reads and the values that it writes.
class Properties : public QWidget {
    Q_OBJECT
public:
    enum Mode { First, Second, Third };
    Q_ENUM(Mode)
    enum Option { NoOption = 0, OptionA = 1, OptionB = 2 };
    Q_DECLARE_FLAGS(Options, Option)
    Q_FLAG(Options)
#define PROPERTY(type, name, initial) \
    Q_PROPERTY(type name MEMBER m_##name) \
public: \
    type m_##name = initial;
    PROPERTY(bool, pBool, true)
    PROPERTY(int, pInt, -5)
    PROPERTY(uint, pUInt, 4000000000u)
    PROPERTY(qlonglong, pLongLong, -9007199254740991LL)
    PROPERTY(qulonglong, pULongLong, 9007199254740991ULL)
    PROPERTY(double, pDouble, 1.5)
    PROPERTY(float, pFloat, 0.1f)
    PROPERTY(short, pShort, 12)
    PROPERTY(ushort, pUShort, 60000)
    PROPERTY(long, pLong, 77)
    PROPERTY(ulong, pULong, 78)
    PROPERTY(char, pChar, 'c')
    PROPERTY(uchar, pUChar, 200)
    PROPERTY(QString, pString, QStringLiteral("text \u00e9\u4e2d"))
    PROPERTY(QByteArray, pByteArray, QByteArray("bytes"))
    PROPERTY(QChar, pQChar, QChar('q'))
    PROPERTY(QDate, pDate, QDate(2026, 12, 31))
    PROPERTY(QTime, pTime, QTime(12, 34, 56))
    PROPERTY(QDateTime, pDateTime, QDateTime(QDate(2026, 12, 31), QTime(12, 34, 56)))
    PROPERTY(QUrl, pUrl, QUrl("http://localhost/a"))
    PROPERTY(QColor, pColor, QColor(1, 2, 3))
    PROPERTY(QFont, pFont, QFont("Sans", 9))
    PROPERTY(QKeySequence, pKeySequence, QKeySequence("Ctrl+A"))
    PROPERTY(QSize, pSize, QSize(3, 4))
    PROPERTY(QSizeF, pSizeF, QSizeF(3.5, 4.5))
    PROPERTY(QPoint, pPoint, QPoint(5, 6))
    PROPERTY(QPointF, pPointF, QPointF(5.5, 6.5))
    PROPERTY(QRect, pRect, QRect(1, 2, 3, 4))
    PROPERTY(QRectF, pRectF, QRectF(1.5, 2.5, 3.5, 4.5))
    PROPERTY(QUuid, pUuid, QUuid("{12345678-1234-1234-1234-123456789012}"))
    PROPERTY(QStringList, pStringList, (QStringList{"a", "b"}))
    PROPERTY(QVariantList, pVariantList, (QVariantList{1, "b", 2.5}))
    PROPERTY(QVariantMap, pVariantMap, (QVariantMap{{"k", 1}, {"l", "m"}}))
    PROPERTY(QVariantHash, pVariantHash, (QVariantHash{{"k", 1}}))
    PROPERTY(QJsonValue, pJsonValue, QJsonValue(3))
    PROPERTY(QJsonObject, pJsonObject, (QJsonObject{{"k", 1}}))
    PROPERTY(QJsonArray, pJsonArray, (QJsonArray{1, 2}))
    PROPERTY(QVariant, pVariant, QVariant(7))
    PROPERTY(Mode, pEnum, Second)
    Q_PROPERTY(Options pFlags READ flags WRITE setFlags)
    Options m_pFlags = OptionA;
    Options flags() const { return m_pFlags; }
    void setFlags(Options value) { m_pFlags = value; }
    PROPERTY(Qt::Alignment, pAlignment, Qt::AlignLeft)
    PROPERTY(Custom, pCustom, Custom())
    PROPERTY(QObject*, pObject, nullptr)
    Q_PROPERTY(int pReadOnly READ readOnly)
    Q_PROPERTY(QString pReadOnlyText READ readOnlyText)
public:
    int readOnly() const { return 42; }
    QString readOnlyText() const { return QStringLiteral("fixed"); }
    explicit Properties(QWidget* parent = nullptr) : QWidget(parent) {
        setObjectName("properties");
        // Dynamic properties
        setProperty("dInt", 3);
        setProperty("dText", "dynamic");
        setProperty("dList", QVariantList{1, 2});
        setProperty("dCustom", QVariant::fromValue(Custom()));
    }
public slots:
    void slotWithoutArgument() { setProperty("dSlot", property("dSlot").toInt() + 1); }
    void slotWithArgument(int value) { setProperty("dSlot", value); }
};

static QList<QVariant> modelValues() {
    return {
        QVariant(), QVariant(true), QVariant(-1), QVariant(4000000000u), QVariant(qlonglong(-5000000000LL)),
        QVariant(qulonglong(5000000000ULL)), QVariant(2.25), QVariant(0.1f), QVariant(QString("text")),
        QVariant(QByteArray("bytes")), QVariant(QChar('x')), QVariant(QDate(2026, 12, 31)), QVariant(QTime(1, 2, 3)),
        QVariant(QDateTime(QDate(2026, 12, 31), QTime(1, 2, 3))), QVariant(QUrl("file:///a")), QVariant(QColor(Qt::red)),
        QVariant(QStringList{"s", "t"}), QVariant(QVariantList{1, "two", 3.5}), QVariant(QVariantMap{{"k", 1}}),
        QVariant(QSize(1, 2)), QVariant(QRect(1, 2, 3, 4)), QVariant(QPointF(1.5, 2)), QVariant::fromValue(Custom()),
        QVariant::fromValue(short(4)), QVariant::fromValue(long(5)), QVariant::fromValue(uchar(6)), QVariant::fromValue('d'),
        QVariant::fromValue(Properties::Third), QVariant::fromValue<QObject*>(nullptr), QVariant::fromValue(QJsonValue(8)),
    };
}

int main(int argc, char** argv) {
    QCoreApplication::setAttribute(Qt::AA_ShareOpenGLContexts);
    QApplication application(argc, argv);
    application.setApplicationName("qt_sample");
    application.setStyle("Fusion");
    application.setEffectEnabled(Qt::UI_AnimateCombo, false);
    application.setCursorFlashTime(0);

    QMainWindow window;
    window.setObjectName("mainWindow");
    window.setWindowTitle("Sample");
    window.setGeometry(40, 60, 1000, 700);
    auto* menu = window.menuBar()->addMenu("File");
    auto* action = menu->addAction("Open");
    action->setObjectName("actionOpen");
    auto* central = new QWidget;
    window.setCentralWidget(central);
    auto* layout = new QHBoxLayout(central);
    auto* left = new QVBoxLayout;
    auto* middle = new QVBoxLayout;
    auto* right = new QVBoxLayout;
    layout->addLayout(left);
    layout->addLayout(middle);
    layout->addLayout(right);

    auto* button = new QPushButton("Push");
    button->setObjectName("button");
    auto* log = new QLabel("clicks: 0");
    log->setObjectName("log");
    QObject::connect(button, &QPushButton::clicked, log, [log]() {
        log->setText("clicks: " + QString::number(log->text().section(' ', 1).toInt() + 1)); });
    QObject::connect(action, &QAction::triggered, log, [log]() { log->setText("clicks: 100"); });
    auto* check = new QCheckBox("Check");
    check->setObjectName("check");
    auto* radio = new QRadioButton("Radio");
    auto* disabled = new QPushButton("Disabled");
    disabled->setEnabled(false);
    auto* hidden = new QPushButton("Hidden", central);
    hidden->setObjectName("hidden");
    hidden->hide();
    auto* line = new QLineEdit("line");
    line->setObjectName("line");
    auto* readOnly = new QLineEdit("read only");
    readOnly->setReadOnly(true);
    auto* plain = new QPlainTextEdit("plain");
    plain->setMaximumHeight(50);
    auto* rich = new QTextEdit("rich");
    rich->setMaximumHeight(50);
    auto* combo = new QComboBox;
    combo->addItems({"one", "two", "three"});
    auto* editable = new QComboBox;
    editable->setEditable(true);
    editable->addItems({"uno", "dos"});
    auto* spin = new QSpinBox;
    spin->setRange(-10, 1000);
    auto* doubleSpin = new QDoubleSpinBox;
    auto* dateTime = new QDateTimeEdit(QDateTime(QDate(2026, 12, 31), QTime(1, 2)));
    auto* date = new QDateEdit(QDate(2026, 12, 31));
    auto* time = new QTimeEdit(QTime(1, 2));
    auto* slider = new QSlider(Qt::Horizontal);
    auto* progress = new QProgressBar;
    progress->setValue(30);
    auto* group = new QGroupBox("Group");
    auto* groupLayout = new QVBoxLayout(group);
    for (QWidget* widget : std::initializer_list<QWidget*>{check, radio, disabled})
        groupLayout->addWidget(widget);
    auto* unnamed = new QWidget;
    unnamed->setAccessibleName("accessible name");
    unnamed->setMinimumHeight(10);
    for (QWidget* widget : std::initializer_list<QWidget*>{
             button, log, group, line, readOnly, plain, rich, combo, editable, spin, doubleSpin, dateTime, date, time, slider,
             progress, unnamed})
        left->addWidget(widget);

    auto* tabs = new QTabWidget;
    tabs->addTab(new QLabel("first page"), "Tab 1");
    tabs->addTab(new QLabel("second page"), "Tab 2");
    auto* tabBar = new QTabBar;
    tabBar->addTab("A");
    tabBar->addTab("B");
    auto* tree = new QTreeView;
    tree->setObjectName("tree");
    auto* treeModel = new QStandardItemModel(tree);
    treeModel->setHorizontalHeaderLabels({"Name", "Value"});
    for (int i = 0; i < 3; ++i) {
        auto* item = new QStandardItem(QString("node %1").arg(i));
        for (int j = 0; j < 3; ++j)
            item->appendRow({new QStandardItem(QString("leaf %1.%2").arg(i).arg(j)), new QStandardItem("v")});
        treeModel->appendRow(item);
    }
    tree->setModel(treeModel);
    auto* list = new QListView;
    auto* listModel = new QStandardItemModel(list);
    for (const char* text : {"red", "green", "blue"})
        listModel->appendRow(new QStandardItem(text));
    list->setModel(listModel);
    auto* empty = new QListView;
    empty->setObjectName("viewWithoutModel");
    empty->setMaximumHeight(20);
    for (QWidget* widget : std::initializer_list<QWidget*>{tabs, tabBar, tree, list, empty})
        middle->addWidget(widget);

    auto* table = new QTableView;
    table->setObjectName("table");
    const auto values = modelValues();
    auto* tableModel = new QStandardItemModel(int(values.size()), 2, table);
    for (int row = 0; row < int(values.size()); ++row) {
        auto* item = new QStandardItem;
        item->setData(values[row], Qt::EditRole);
        tableModel->setItem(row, 0, item);
        auto* fixed = new QStandardItem(QString("fixed %1").arg(row));
        fixed->setEditable(false);
        tableModel->setItem(row, 1, fixed);
    }
    table->setModel(tableModel);
    auto* scene = new QGraphicsScene(0, 0, 200, 100);
    auto* textItem = scene->addText("graphics text");
    auto* simple = scene->addSimpleText("simple text");
    simple->setPos(0, 30);
    auto* rectangle = scene->addRect(5, 60, 30, 20);
    auto* child = new QGraphicsSimpleTextItem("child", rectangle);
    Q_UNUSED(textItem);
    Q_UNUSED(child);
    auto* proxied = new QPushButton("proxied");
    scene->addWidget(proxied)->setPos(100, 50);
    auto* graphics = new QGraphicsView(scene);
    auto* properties = new Properties;
    properties->setMinimumHeight(10);
    for (QWidget* widget : std::initializer_list<QWidget*>{table, graphics, properties})
        right->addWidget(widget);
    window.show();

#ifndef WITHOUT_QUICK
    QQuickView view;
    view.setTitle("Quick sample");
    view.setObjectName("quickView");
    auto* component = new QQmlComponent(view.engine(), &view);
    component->setData(R"(
        import QtQuick 2.15
        Rectangle {
            id: root; objectName: "root"; width: 300; height: 300; color: "white"
            property string title: "root title"
            property int clicks: 0
            Text { objectName: "text"; text: "quick text " + root.clicks; x: 10; y: 10 }
            TextInput { objectName: "input"; text: "quick input"; x: 10; y: 40; width: 100 }
            TextEdit { objectName: "edit"; text: "quick edit"; x: 10; y: 70; width: 100 }
            Rectangle { objectName: "quickButton"; x: 10; y: 100; width: 80; height: 30; color: "gray"
                        property var value: 12.5
                        MouseArea { objectName: "area"; anchors.fill: parent; onClicked: root.clicks += 1 } }
            ListView { objectName: "listView"; x: 10; y: 150; width: 100; height: 90; model: ["x", "y", "z"]
                       delegate: Text { text: modelData; height: 20 } }
            Item { objectName: "hiddenItem"; visible: false; enabled: false; width: 5; height: 5 }
        }
    )", QUrl());
    QObject* rootItem = component->create();
    if (!rootItem)
        fprintf(stderr, "QML error: %s\n", component->errorString().toUtf8().constData());
    view.setContent(QUrl(), component, rootItem);
    view.setGeometry(1060, 60, 300, 300);
    view.show();
#endif
    button->setFocus();
    return application.exec();
}

#include "qt_sample.moc"
