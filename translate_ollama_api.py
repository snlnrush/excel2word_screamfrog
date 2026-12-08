import asyncio
import os
import deepl
import logging
import pandas as pd
from docx import Document
from dotenv import load_dotenv
from docx.shared import RGBColor
from ollama import Client


SITE_NAME = 'welwet'
FULL_SITE_NAME = 'welwet.net'

# PATH_FILE = f'K:\\Work\\Audit_projects\\{FULL_SITE_NAME}\\tech-seo-audit-{SITE_NAME}.xlsx'
PATH_FILE = f'E:\\Work\\Audit_projects\\{FULL_SITE_NAME}\\tech-seo-audit-welwet.xlsx'
SHEET = '1 - Issues Overview'
DOC = 'E:\\Work\\Audit_projects\\ScreaF2Word\\template_base.docx'
DOC_NEW = f'E:\\Work\\Audit_projects\\ScreaF2Word\\tech-seo-audit-{SITE_NAME}.docx'
SRC = 'EN'
DEST = 'RU'
TRAN = True

PRIORITY_COLORS = {
    'HIGH': RGBColor(0xC0, 0x00, 0x00),    # красный
    'MEDIUM': RGBColor(0xE3, 0x6C, 0x09),  # оранжевый
}

logging.basicConfig()
logging.getLogger('deepl').setLevel(logging.DEBUG)


load_dotenv()

auth_key = os.getenv("API_KEY")  # Replace with your key

deepl_client = deepl.DeepLClient(auth_key)


def text_translator(text: str):
	client = Client(host="http://localhost:11434")
	res = client.chat(
		model="qwen3:8b", think=False,
		messages=[
			{"role": "system", "content": f"Переведи с {SRC} языка на {DEST} язык. Только перевод."},
			{"role": "user", "content": f"{text}"},
		],
		options={"temperature": 0, "num_ctx": 8192},
		keep_alive="30m",
	)
	print(res.message.content)
	return res.message.content # доступно и res["message"]["content"]


def main():
	# file = pd.ExcelFile('K\\Work\\Audit_projects\\goodsnus.in.ua\\tech-seo-audit-goodsnus.xlsx')

	with pd.ExcelFile(PATH_FILE) as xlsx:
		df1 = pd.read_excel(xlsx, SHEET)

	print(df1.head(10))
	print(df1.size)
	print(df1.Description)

	doc = Document()
	doc.styles['Normal'].font.name = 'Calibri' # тип шрифта для всего документа

	#idx = 1

	for idx, datas in enumerate(zip(df1['Issue Name'], df1['Issue Type'], df1.Description, df1['Issue Priority'], df1['URLs'], df1['How To Fix']), start=1):

		issue, issue_type, entry, priority, n_urls, h2_fix = datas
		print(f'Issue type: {issue_type}')
		print(f'Issue name: {issue}')
		print(f'(Issue Priority: {priority})')
		print(entry)

		txt_issue_name = f'{idx}. Issue name: "{issue.capitalize()}"'
		txt_issue_type = f'Issue type: "{issue_type.capitalize()}'
		txt_issue_priority = f'Issue priority: {priority.upper()}'
		txt_detected_urls = f'Detected URLs: {n_urls}'
		txt_entry = entry
		txt_fix_head = 'How to fix'
		txt_h2_fix = h2_fix

		# print(text_translator(txt_issue_name))

		if TRAN:
			task_txt_issue_name = text_translator(txt_issue_name)
			task_txt_issue_type = text_translator(txt_issue_type)
			task_txt_issue_priority = text_translator(txt_issue_priority)
			task_txt_detected_urls = text_translator(txt_detected_urls)
			task_txt_entry = text_translator(txt_entry)
			task_txt_fix_head = text_translator(txt_fix_head)
			task_txt_h2_fix = text_translator(txt_h2_fix)


		txt_issue_name = task_txt_issue_name
		txt_issue_type = task_txt_issue_type
		txt_issue_priority = task_txt_issue_priority
		txt_detected_urls = task_txt_detected_urls
		txt_entry = task_txt_entry
		txt_fix_head = task_txt_fix_head
		txt_h2_fix = task_txt_h2_fix


		print(txt_issue_name)
		print(txt_h2_fix)

		doc.add_heading(txt_issue_name, level=1)

		# doc.add_heading(f'{txt_issue_priority} | {txt_detected_urls}', level=3)

		heading = doc.add_heading(level=3)
		priority_run = heading.add_run(txt_issue_priority)

		color = PRIORITY_COLORS.get(priority.upper())
		if color is not None:
			priority_run.font.color.rgb = color
			priority_run.font.bold = True

		heading.add_run(f' | {txt_detected_urls}')

	#	paragraph = doc.add_paragraph(txt_entry)
		doc.add_paragraph(txt_issue_type)
		doc.add_paragraph(txt_entry)
	#	paragraph.style.font.name = 'Calibri'
		doc.add_heading(txt_fix_head, level=3)
		doc.add_paragraph(txt_h2_fix)

		# idx += 1

	doc.save(DOC_NEW)


if __name__ == '__main__':
	main()
