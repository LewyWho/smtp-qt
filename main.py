import json
import re
import smtplib
import ssl
import sys
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path
from typing import List

from openpyxl import load_workbook
from PyQt6.QtCore import QThread, pyqtSignal
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QPlainTextEdit,
    QProgressBar,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)


APP_TITLE = "Почтовая рассылка из Excel"
SETTINGS_FILE = Path("smtp_settings.json")
EMAIL_COLUMN_NAME = "Адрес электронной почты"
ORG_COLUMN_CANDIDATES = [
    "Краткое наименование объекта / Краткое наименование",
    "Краткое наименование",
]


@dataclass
class Recipient:
    organization: str
    emails: List[str]


@dataclass
class EmailTemplate:
    name: str
    subject: str
    body: str
    signature: str


def parse_emails(raw_value: str) -> List[str]:
    if not raw_value:
        return []

    parts = re.split(r"[;,\n]+", str(raw_value))
    result = []
    seen = set()
    for part in parts:
        email = part.strip()
        if not email:
            continue
        lowered = email.lower()
        if lowered not in seen:
            seen.add(lowered)
            result.append(email)
    return result


def read_recipients_from_excel(file_path: str) -> List[Recipient]:
    workbook = load_workbook(file_path, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]

    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        return []

    header = [str(cell).strip() if cell is not None else "" for cell in rows[0]]

    try:
        email_index = header.index(EMAIL_COLUMN_NAME)
    except ValueError as exc:
        raise ValueError(
            f"В Excel не найден столбец '{EMAIL_COLUMN_NAME}'."
        ) from exc

    org_index = None
    for candidate in ORG_COLUMN_CANDIDATES:
        if candidate in header:
            org_index = header.index(candidate)
            break

    if org_index is None:
        raise ValueError(
            "В Excel не найден столбец с кратким наименованием организации."
        )

    recipients: List[Recipient] = []
    for row in rows[1:]:
        if row is None:
            continue

        organization = str(row[org_index]).strip() if row[org_index] is not None else ""
        raw_emails = str(row[email_index]).strip() if row[email_index] is not None else ""
        emails = parse_emails(raw_emails)

        if organization and emails:
            recipients.append(Recipient(organization=organization, emails=emails))

    return recipients


class EmailSenderThread(QThread):
    progress_changed = pyqtSignal(int, int, str)
    log_message = pyqtSignal(str)
    finished_with_result = pyqtSignal(int, int)
    failed = pyqtSignal(str)

    def __init__(
        self,
        smtp_host: str,
        smtp_port: int,
        smtp_email: str,
        smtp_password: str,
        use_ssl: bool,
        use_starttls: bool,
        subject: str,
        body_template: str,
        signature: str,
        recipients: List[Recipient],
    ):
        super().__init__()
        self.smtp_host = smtp_host
        self.smtp_port = smtp_port
        self.smtp_email = smtp_email
        self.smtp_password = smtp_password
        self.use_ssl = use_ssl
        self.use_starttls = use_starttls
        self.subject = subject
        self.body_template = body_template
        self.signature = signature
        self.recipients = recipients

    def build_message_text(self, organization: str) -> str:
        body = self.body_template.replace("{organization}", organization)
        signature = self.signature.replace("{organization}", organization)

        if signature.strip():
            return f"{body.rstrip()}\n\n{signature.strip()}"
        return body.rstrip()

    def create_client(self):
        context = ssl.create_default_context()
        if self.use_ssl:
            client = smtplib.SMTP_SSL(self.smtp_host, self.smtp_port, context=context, timeout=30)
        else:
            client = smtplib.SMTP(self.smtp_host, self.smtp_port, timeout=30)
            client.ehlo()
            if self.use_starttls:
                client.starttls(context=context)
                client.ehlo()
        client.login(self.smtp_email, self.smtp_password)
        return client

    def run(self):
        total = len(self.recipients)
        success_count = 0
        error_count = 0

        try:
            with self.create_client() as client:
                for index, recipient in enumerate(self.recipients, start=1):
                    try:
                        message = EmailMessage()
                        message["From"] = self.smtp_email
                        message["To"] = ", ".join(recipient.emails)
                        message["Subject"] = self.subject.replace("{organization}", recipient.organization)
                        message.set_content(self.build_message_text(recipient.organization))

                        client.send_message(message)
                        success_count += 1
                        info = (
                            f"Отправлено: {recipient.organization} -> "
                            f"{'; '.join(recipient.emails)}"
                        )
                        self.log_message.emit(info)
                        self.progress_changed.emit(index, total, info)
                    except Exception as exc:  # noqa: BLE001
                        error_count += 1
                        info = (
                            f"Ошибка отправки для {recipient.organization} -> "
                            f"{'; '.join(recipient.emails)}: {exc}"
                        )
                        self.log_message.emit(info)
                        self.progress_changed.emit(index, total, info)
        except Exception as exc:  # noqa: BLE001
            self.failed.emit(f"Не удалось подключиться к SMTP: {exc}")
            return

        self.finished_with_result.emit(success_count, error_count)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(1200, 800)

        self.recipients: List[Recipient] = []
        self.templates: List[EmailTemplate] = []
        self.sender_thread: EmailSenderThread | None = None

        self.file_path_edit = QLineEdit()
        self.file_path_edit.setReadOnly(True)

        self.load_excel_button = QPushButton("Загрузить Excel")
        self.load_excel_button.clicked.connect(self.load_excel_file)

        self.recipient_count_label = QLabel("Получателей: 0")

        self.table = QTableWidget(0, 2)
        self.table.setHorizontalHeaderLabels(["Организация", "Email адреса"])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.horizontalHeader().setSectionResizeMode(0, self.table.horizontalHeader().ResizeMode.Stretch)
        self.table.verticalHeader().setVisible(False)

        self.smtp_host_edit = QLineEdit()
        self.smtp_port_spin = QSpinBox()
        self.smtp_port_spin.setRange(1, 65535)
        self.smtp_port_spin.setValue(465)
        self.smtp_email_edit = QLineEdit()
        self.smtp_password_edit = QLineEdit()
        self.smtp_password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.use_ssl_checkbox = QCheckBox("Использовать SSL")
        self.use_ssl_checkbox.setChecked(True)
        self.use_starttls_checkbox = QCheckBox("Использовать STARTTLS")
        self.use_starttls_checkbox.setChecked(False)

        self.subject_edit = QLineEdit()
        self.subject_edit.setPlaceholderText("Например: Информация для {organization}")

        self.template_combo = QComboBox()
        self.template_combo.currentIndexChanged.connect(self.apply_selected_template)
        self.add_template_button = QPushButton("Сохранить шаблон")
        self.add_template_button.clicked.connect(self.save_template)
        self.delete_template_button = QPushButton("Удалить шаблон")
        self.delete_template_button.clicked.connect(self.delete_selected_template)

        self.body_edit = QPlainTextEdit()
        self.body_edit.setPlaceholderText(
            "Введите текст письма. Можно использовать {organization} для подстановки названия организации."
        )

        self.signature_edit = QPlainTextEdit()
        self.signature_edit.setPlaceholderText("Введите подпись письма")
        self.signature_edit.setFixedHeight(100)

        self.send_button = QPushButton("Отправить письма")
        self.send_button.clicked.connect(self.start_sending)

        self.save_settings_button = QPushButton("Сохранить настройки")
        self.save_settings_button.clicked.connect(self.save_settings)

        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)

        self.log_edit = QPlainTextEdit()
        self.log_edit.setReadOnly(True)

        self.use_ssl_checkbox.toggled.connect(self.on_ssl_toggled)
        self.load_settings()
        self._build_ui()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)

        root_layout = QVBoxLayout(central)

        file_layout = QHBoxLayout()
        file_layout.addWidget(QLabel("Excel файл:"))
        file_layout.addWidget(self.file_path_edit)
        file_layout.addWidget(self.load_excel_button)
        file_layout.addWidget(self.recipient_count_label)
        root_layout.addLayout(file_layout)

        content_layout = QGridLayout()
        root_layout.addLayout(content_layout)

        recipients_group = QGroupBox("Получатели")
        recipients_layout = QVBoxLayout(recipients_group)
        recipients_layout.addWidget(self.table)
        content_layout.addWidget(recipients_group, 0, 0)

        right_panel = QVBoxLayout()
        content_layout.addLayout(right_panel, 0, 1)

        smtp_group = QGroupBox("Настройки SMTP")
        smtp_layout = QFormLayout(smtp_group)
        smtp_layout.addRow("SMTP сервер:", self.smtp_host_edit)
        smtp_layout.addRow("Порт:", self.smtp_port_spin)
        smtp_layout.addRow("Email:", self.smtp_email_edit)
        smtp_layout.addRow("Пароль:", self.smtp_password_edit)
        smtp_layout.addRow("", self.use_ssl_checkbox)
        smtp_layout.addRow("", self.use_starttls_checkbox)
        smtp_layout.addRow("", self.save_settings_button)
        right_panel.addWidget(smtp_group)

        message_group = QGroupBox("Письмо")
        message_layout = QFormLayout(message_group)
        template_buttons_layout = QHBoxLayout()
        template_buttons_layout.addWidget(self.add_template_button)
        template_buttons_layout.addWidget(self.delete_template_button)
        message_layout.addRow("Шаблон:", self.template_combo)
        message_layout.addRow("", template_buttons_layout)
        message_layout.addRow("Тема:", self.subject_edit)
        message_layout.addRow("Текст письма:", self.body_edit)
        message_layout.addRow("Подпись:", self.signature_edit)
        right_panel.addWidget(message_group)

        root_layout.addWidget(self.send_button)
        root_layout.addWidget(self.progress_bar)

        log_group = QGroupBox("Журнал отправки")
        log_layout = QVBoxLayout(log_group)
        log_layout.addWidget(self.log_edit)
        root_layout.addWidget(log_group)

        content_layout.setColumnStretch(0, 3)
        content_layout.setColumnStretch(1, 2)

    def on_ssl_toggled(self, checked: bool):
        if checked:
            self.use_starttls_checkbox.setChecked(False)

    def load_excel_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите Excel файл",
            "",
            "Excel Files (*.xlsx *.xlsm *.xltx *.xltm)",
        )
        if not file_path:
            return

        try:
            self.recipients = read_recipients_from_excel(file_path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Ошибка", str(exc))
            return

        self.file_path_edit.setText(file_path)
        self.fill_table()
        self.log(f"Загружен файл: {file_path}")

    def fill_table(self):
        self.table.setRowCount(len(self.recipients))
        for row_index, recipient in enumerate(self.recipients):
            self.table.setItem(row_index, 0, QTableWidgetItem(recipient.organization))
            self.table.setItem(row_index, 1, QTableWidgetItem("; ".join(recipient.emails)))
        self.recipient_count_label.setText(f"Получателей: {len(self.recipients)}")

    def log(self, text: str):
        self.log_edit.appendPlainText(text)

    def save_settings(self, show_message: bool = True):
        data = {
            "smtp_host": self.smtp_host_edit.text().strip(),
            "smtp_port": self.smtp_port_spin.value(),
            "smtp_email": self.smtp_email_edit.text().strip(),
            "smtp_password": self.smtp_password_edit.text(),
            "use_ssl": self.use_ssl_checkbox.isChecked(),
            "use_starttls": self.use_starttls_checkbox.isChecked(),
            "subject": self.subject_edit.text().strip(),
            "body": self.body_edit.toPlainText(),
            "signature": self.signature_edit.toPlainText(),
            "templates": [
                {
                    "name": template.name,
                    "subject": template.subject,
                    "body": template.body,
                    "signature": template.signature,
                }
                for template in self.templates
            ],
        }
        SETTINGS_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        if show_message:
            QMessageBox.information(self, "Готово", "Настройки сохранены.")

    def load_settings(self):
        if not SETTINGS_FILE.exists():
            return
        try:
            data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        except Exception:
            return

        self.smtp_host_edit.setText(data.get("smtp_host", ""))
        self.smtp_port_spin.setValue(int(data.get("smtp_port", 465)))
        self.smtp_email_edit.setText(data.get("smtp_email", ""))
        self.smtp_password_edit.setText(data.get("smtp_password", ""))
        self.use_ssl_checkbox.setChecked(bool(data.get("use_ssl", True)))
        self.use_starttls_checkbox.setChecked(bool(data.get("use_starttls", False)))
        self.subject_edit.setText(data.get("subject", ""))
        self.body_edit.setPlainText(data.get("body", ""))
        self.signature_edit.setPlainText(data.get("signature", ""))
        self.templates = [
            EmailTemplate(
                name=item.get("name", "Без названия"),
                subject=item.get("subject", ""),
                body=item.get("body", ""),
                signature=item.get("signature", ""),
            )
            for item in data.get("templates", [])
            if isinstance(item, dict)
        ]
        self.refresh_templates_combo()

    def refresh_templates_combo(self):
        current_name = self.template_combo.currentData() if hasattr(self, "template_combo") else None
        self.template_combo.blockSignals(True)
        self.template_combo.clear()
        self.template_combo.addItem("-- Без шаблона --", None)
        for template in self.templates:
            self.template_combo.addItem(template.name, template.name)

        if current_name:
            index = self.template_combo.findData(current_name)
            if index >= 0:
                self.template_combo.setCurrentIndex(index)
            else:
                self.template_combo.setCurrentIndex(0)
        else:
            self.template_combo.setCurrentIndex(0)
        self.template_combo.blockSignals(False)

    def apply_selected_template(self, _index: int = 0):
        template_name = self.template_combo.currentData()
        if not template_name:
            return

        template = next((item for item in self.templates if item.name == template_name), None)
        if template is None:
            return

        self.subject_edit.setText(template.subject)
        self.body_edit.setPlainText(template.body)
        self.signature_edit.setPlainText(template.signature)
        self.log(f"Применен шаблон: {template.name}")

    def save_template(self):
        name, accepted = QInputDialog.getText(self, "Новый шаблон", "Название шаблона:")
        if not accepted:
            return

        name = name.strip()
        if not name:
            QMessageBox.warning(self, "Внимание", "Название шаблона не может быть пустым.")
            return

        template = EmailTemplate(
            name=name,
            subject=self.subject_edit.text().strip(),
            body=self.body_edit.toPlainText(),
            signature=self.signature_edit.toPlainText(),
        )

        existing_index = next((i for i, item in enumerate(self.templates) if item.name == name), -1)
        if existing_index >= 0:
            answer = QMessageBox.question(
                self,
                "Подтверждение",
                f"Шаблон '{name}' уже существует. Перезаписать его?",
            )
            if answer != QMessageBox.StandardButton.Yes:
                return
            self.templates[existing_index] = template
        else:
            self.templates.append(template)

        self.refresh_templates_combo()
        index = self.template_combo.findData(name)
        if index >= 0:
            self.template_combo.setCurrentIndex(index)
        self.save_settings(show_message=False)
        self.log(f"Шаблон сохранен: {name}")

    def delete_selected_template(self):
        template_name = self.template_combo.currentData()
        if not template_name:
            QMessageBox.information(self, "Шаблоны", "Сначала выберите шаблон для удаления.")
            return

        answer = QMessageBox.question(
            self,
            "Подтверждение",
            f"Удалить шаблон '{template_name}'?",
        )
        if answer != QMessageBox.StandardButton.Yes:
            return

        self.templates = [template for template in self.templates if template.name != template_name]
        self.refresh_templates_combo()
        self.save_settings(show_message=False)
        self.log(f"Шаблон удален: {template_name}")

    def validate_before_send(self) -> bool:
        if not self.recipients:
            QMessageBox.warning(self, "Внимание", "Сначала загрузите Excel файл с получателями.")
            return False

        if not self.smtp_host_edit.text().strip():
            QMessageBox.warning(self, "Внимание", "Укажите SMTP сервер.")
            return False

        if not self.smtp_email_edit.text().strip():
            QMessageBox.warning(self, "Внимание", "Укажите email отправителя.")
            return False

        if not self.smtp_password_edit.text():
            QMessageBox.warning(self, "Внимание", "Укажите пароль от почты.")
            return False

        if not self.subject_edit.text().strip():
            QMessageBox.warning(self, "Внимание", "Укажите тему письма.")
            return False

        if not self.body_edit.toPlainText().strip():
            QMessageBox.warning(self, "Внимание", "Введите текст письма.")
            return False

        if self.use_ssl_checkbox.isChecked() and self.use_starttls_checkbox.isChecked():
            QMessageBox.warning(self, "Внимание", "Выберите либо SSL, либо STARTTLS.")
            return False

        return True

    def start_sending(self):
        if not self.validate_before_send():
            return

        self.save_settings(show_message=False)
        self.progress_bar.setMaximum(len(self.recipients))
        self.progress_bar.setValue(0)
        self.send_button.setEnabled(False)
        self.log("Начинаю отправку писем...")

        self.sender_thread = EmailSenderThread(
            smtp_host=self.smtp_host_edit.text().strip(),
            smtp_port=self.smtp_port_spin.value(),
            smtp_email=self.smtp_email_edit.text().strip(),
            smtp_password=self.smtp_password_edit.text(),
            use_ssl=self.use_ssl_checkbox.isChecked(),
            use_starttls=self.use_starttls_checkbox.isChecked(),
            subject=self.subject_edit.text().strip(),
            body_template=self.body_edit.toPlainText(),
            signature=self.signature_edit.toPlainText(),
            recipients=self.recipients,
        )
        self.sender_thread.progress_changed.connect(self.on_progress_changed)
        self.sender_thread.log_message.connect(self.log)
        self.sender_thread.finished_with_result.connect(self.on_send_finished)
        self.sender_thread.failed.connect(self.on_send_failed)
        self.sender_thread.start()

    def on_progress_changed(self, current: int, total: int, _message: str):
        self.progress_bar.setMaximum(total)
        self.progress_bar.setValue(current)

    def on_send_finished(self, success_count: int, error_count: int):
        self.send_button.setEnabled(True)
        QMessageBox.information(
            self,
            "Завершено",
            f"Отправка завершена. Успешно: {success_count}, ошибок: {error_count}",
        )

    def on_send_failed(self, message: str):
        self.send_button.setEnabled(True)
        self.log(message)
        QMessageBox.critical(self, "Ошибка SMTP", message)


def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
