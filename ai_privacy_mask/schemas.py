"""한글 문서를 저장할 때 쓰는 libxml2의 스키마 준비를 미리 해 둔다. 여러 스레드로 일하는 프로그램이 켜질 때 부른다.

이 준비는 처음 한 번이 스레드에 안전하지 않다. 켠 뒤 처음으로 두 문서를 함께 저장하면 멀쩡한 문서가 저장되지 않거나 프로그램이 꺼진다.
"""

from lxml import etree

etree.XMLSchema(etree.XML('<schema xmlns="http://www.w3.org/2001/XMLSchema"/>'))
