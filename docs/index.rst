.. Docform documentation master file, created by
   sphinx-quickstart on Thu Mar 12 17:32:17 2015.
   You can adapt this file completely to your liking, but it should at least
   contain the root `toctree` directive.

Welcome to Docform's documentation!
===================================

.. rubric:: Quickstart

To install using pip::

    pip install docform

First, create a Word document and put Jinja2 placeholders such as
``{{ company_name }}`` directly in the document wherever the data should go.
Save it as ``my_word_template.docx``. For example, the document could contain::

    Offer for {{ company_name }}

Usage::

    from docform import DocxTemplate

    doc = DocxTemplate("my_word_template.docx")
    context = { 'company_name' : "World company" }
    doc.render(context)
    doc.save("generated_doc.docx")

Introduction
------------

This package uses 2 major packages :

- python-docx for reading, writing and creating sub documents
- jinja2 for managing tags inserted into the template docx

Docform has been created because python-docx is powerful for creating documents but not for modifying them.

The idea is to begin to create an example of the document you want to generate with microsoft word, it can be as complex as you want :
pictures, index tables, footer, header, variables, anything you can do with word.
Then, as you are still editing the document with microsoft word, you insert jinja2-like tags directly in the document.
You save the document as a .docx file (xml format) : it will be your .docx template file.

Now you can use Docform to generate as many word documents you want from this .docx template and context variables you will associate.

Jinja2-like syntax
------------------

As the Jinja2 package is used, one can use all jinja2 tags and filters inside the word document.
Nevertheless there are some restrictions and extensions to make it work inside a word document:

Restrictions
++++++++++++

The usual jinja2 tags, are only to be used inside the same run of a same paragraph, it can not be used across several paragraphs, table rows, runs.
If you want to manage paragraphs, table rows and a whole run with its style, you must use special tag syntax as explained in next chapter.

**Note:**

a 'run' for Microsoft Word is a sequence of characters with the same style.
For example, if you create a paragraph with all characters of the same style,
MS Word will create internally only one 'run' in the paragraph. Now,
if you put in bold a text in the middle of this paragraph,
word will transform the previous 'run' into 3 different 'runs' (normal - bold - normal).

Extensions
++++++++++

Tags
....

In order to manage paragraphs, table rows, table columns, runs, special syntax has to be used::

   {%p jinja2_tag %} for paragraphs
   {%tr jinja2_tag %} for table rows
   {%tc jinja2_tag %} for table columns
   {%r jinja2_tag %} for runs

By using these tags, Docform will take care to put the real jinja2 tags (without the `p`, `tr`, `tc` or `r`) at the right place into the document's xml source code.
In addition, these tags also tell Docform to **remove** the paragraph, table row, table column or run where the tags are located.

For example, if you have this kind of template::

   {%p if display_paragraph %}
   One or many paragraphs
   {%p endif %}

The first and last paragraphs (those containing ``{%p ... %}`` tags) will never appear in generated docx, regardless of the ``display_paragraph`` value.

Here only::

   One or many paragraphs

will appear in generated docx if ``display_paragraph`` is True, otherwise, no paragraph at all are displayed.

**IMPORTANT :** Always put space after a starting tag delimiter and a space before the ending one :

Avoid::

   {%if something%}
   {%pif display_paragraph%}

Use instead::

   {% if something %}
   {%p if display_paragraph %}

**IMPORTANT** : Do not use ``{%p``, ``{%tr``, ``{%tc`` or ``{%r`` twice in the same
paragraph, row, column or run. Example :

Do not use this::

   {%p if display_paragraph %}Here is my paragraph {%p endif %}

But use this instead in your docx template::

   {%p if display_paragraph %}
   Here is my paragraph
   {%p endif %}

This syntax is possible because MS Word considers each line as a new paragraph (if you do not use SHIFT-RETURN).

Display variables
.................

As part of jinja2, one can used double braces::

   {{ <var> }}

if ``<var>`` is a string, ``\n``, ``\a``, ``\t`` and ``\f`` will be translated respectively into newlines, new paragraphs, tabs and page breaks

But if ``<var>`` is a RichText_ object, you must specify that you are changing the actual 'run'::

   {{r <var> }}

Note the ``r`` right after the opening braces.

**VERY IMPORTANT :** Variables must not contains characters like ``<``, ``>`` and ``&`` unless using Escaping_

Dictionary keys named like dictionary methods must use bracket notation. For
example, use ``{{ soil['pop'] }}`` for ``context = {'soil': {'pop': 2}}``.
``{{ soil.pop }}`` resolves to the dictionary ``pop`` method instead of the
``'pop'`` key. With autoescaping disabled, rendering that method representation
can produce invalid XML; ``autoescape=True`` prevents the invalid XML but does
not select the dictionary key for you.

**IMPORTANT :** Always put space after a starting var delimiter and a space before the ending one :

Avoid::

   {{myvariable}}
   {{rmyrichtext}}

Use instead::

   {{ myvariable }}
   {{r myrichtext }}

Comments
........

You can add jinja-like comments in your template::

   {#p this is a comment as a paragraph #}
   {#tr this is a comment as a table row #}
   {#tc this is a comment as a table cell #}

See tests/templates/comments_tpl.docx for an example.

Split and merge text
....................

* You can merge a jinja2 tag with previous line by using  ``{%-``
* You can merge a jinja2 tag with next line by using ``-%}``

A text containing Jinja2 tags may be unreadable if too long::

   My house is located {% if living_in_town %} in urban area {% else %} in countryside {% endif %} and I love it.

One can use *ENTER* or *SHIFT+ENTER* to split a text like below, then use ``{%-`` and ``-%}`` to tell Docform to merge the whole thing::

   My house is located
   {%- if living_in_town -%}
    in urban area
   {%- else -%}
    in countryside
   {%- endif -%}
    and I love it.

**IMPORTANT :**  Use an unbreakable space (*CTRL+SHIFT+SPACE*) when a space is wanted at line beginning or ending.

**IMPORTANT 2 :** ``{%- xxx -%}`` tags must be alone in a line : do not add some text before or after on the same line.

Escaping delimiters
...................

In order to display ``{%``, ``%}``, ``{{`` or ``}}``, one can use::

   {_%, %_}, {_{ or  }_}

The characters of an escaped delimiter can have different Word formatting.
A tab or line break between the characters interrupts the delimiter and is preserved.

Tables
......

Spanning
~~~~~~~~

You can span table cells horizontally in two ways, by using ``colspan`` tag (see tests/dynamic_table.py)::

   {% colspan <var> %}

`<var>` must contain an integer for the number of columns to span. See tests/test_files/dynamic_table.py for an example.

A cell merged horizontally in the Word template keeps its column span when
it is repeated with a ``{%tc for ... %}`` loop. The rendered grid uses the
sum of those spans, not just the number of cells in the row.

You can also span horizontally within a for loop (see tests/horizontal_merge.py)::

   {% hm %}

You can also merge cells vertically within a for loop (see tests/vertical_merge.py)::

   {% vm %}

Nested row loops with vertical merges
~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

A ``{%tr ... %}`` tag removes its entire row, not just the cell containing
the tag. Put each opening and closing tag in a row of its own. Don't merge
cells across those rows in the template: the label in the first cell of a
merged region can disappear with the row containing it.

``{% vm %}`` starts a vertical merge at the first iteration of the
innermost loop. If a label needs to span iterations of an outer loop, leave
its column blank in the template and merge it after rendering.

For example, create an unmerged three-column table in ``template.docx``,
with one row per entry below. Leave cells with no text empty.

.. list-table::
   :header-rows: 1

   * - Category
     - Item
     - Colour
   * - ``{%tr for group in groups %}``
     -
     -
   * - ``{%tr for item in group['items'] %}``
     -
     -
   * - ``{%tr for colour in item['colours'] %}``
     -
     -
   * -
     - ``{{ item['name'] }}{% vm %}``
     - ``{{ colour }}``
   * - ``{%tr endfor %}``
     -
     -
   * - ``{%tr endfor %}``
     -
     -
   * - ``{%tr endfor %}``
     -
     -

Render first, then use python-docx to merge the blank category cells::

   from io import BytesIO

   from docx import Document
   from docform import DocxTemplate

   groups = [
       {"name": "Fruit", "items": [
           {"name": "Apple", "colours": ["green", "red"]},
           {"name": "Banana", "colours": ["yellow"]},
       ]},
       {"name": "Vegetable", "items": [
           {"name": "Carrot", "colours": ["orange"]},
       ]},
   ]

   template = DocxTemplate("template.docx")
   template.render({"groups": groups}, autoescape=True)
   rendered = BytesIO()
   template.save(rendered)
   rendered.seek(0)
   document = Document(rendered)

   # This example has one table, with one header row and one row per colour.
   table = document.tables[0]
   row = 1
   for group in groups:
       count = sum(len(item["colours"]) for item in group["items"])
       if count == 0:
           continue
       cell = table.cell(row, 0)
       if count > 1:
           cell = cell.merge(table.cell(row + count - 1, 0))
       cell.paragraphs[0].add_run(group["name"])
       row += count

   document.save("grouped.docx")

The Fruit cell spans all three fruit rows; the Apple cell spans its two
colour rows. A category with no rendered rows is skipped. If you add a header
row or filter the colours in the template, adjust the starting row or count
to match the rendered table.

Cell color
~~~~~~~~~~

There is a special case when you want to change the background color of a table cell, you must put the following tag at the very beginning of the cell::

   {% cellbg <var> %}

`<var>` must contain the color's hexadecimal code *without* the hash sign

Grouped column headers
~~~~~~~~~~~~~~~~~~~~~~

Use nested ``{%tc for ... %}`` loops to put one heading over a group of
columns. In the heading row, ``{% hm %}`` keeps the first cell from the
inner loop and spans the columns produced by that loop. In the second row,
omit ``{% hm %}`` to keep one cell per child.

Create a table with two rows and six cells per row in ``template.docx``.
Use one cell per entry; the cells with control tags are removed from both
rows at render time.

.. list-table::
   :header-rows: 1

   * - Cell
     - Heading row
     - Detail row
   * - 1
     - Region
     - Office
   * - 2
     - ``{%tc for group in groups %}``
     - ``{%tc for group in groups %}``
   * - 3
     - ``{%tc for office in group['offices'] %}``
     - ``{%tc for office in group['offices'] %}``
   * - 4
     - ``{% hm %}{{ group['name'] }}``
     - ``{{ office }}``
   * - 5
     - ``{%tc endfor %}``
     - ``{%tc endfor %}``
   * - 6
     - ``{%tc endfor %}``
     - ``{%tc endfor %}``

Render both rows from the same groups::

   from docform import DocxTemplate

   groups = [
       {"name": "North", "offices": ["Albany", "Boston"]},
       {"name": "South", "offices": ["Austin", "Miami", "Tampa"]},
   ]
   template = DocxTemplate("template.docx")
   template.render({"groups": groups}, autoescape=True)
   template.save("grouped-columns.docx")

The North heading spans two offices and South spans three. An empty group
adds no cells. Each office in this template occupies one grid column. If an
iteration emits several cells or cells of different spans, don't assume the
heading covers them all: ``{% hm %}`` multiplies the heading cell's existing
span by the inner loop length, not by the widths of the cells below it.

.. _RichText:

RichText
--------

When you use ``{{ <var> }}`` tag in your template, it will be replaced by the string contained within `var` variable.
BUT it will keep the current style.
If you want to add dynamically changeable style, you have to use both : the ``{{r <var> }}`` tag AND a ``RichText`` object within `var` variable.
You can set properties such as color, bold, italic, size and font, or define a reusable character style in Word.
The ``style=`` argument to ``RichText()`` and ``RichText.add()`` takes the ID of a *character* style in the template,
not a paragraph style ID. For example, use ``RichText('Important', style='Emphasis')`` with ``{{r message }}``.
For a linked style, use the ID of its character counterpart, not its paragraph ID.
Docform does not look up the style or raise an error for a style of the wrong type.
Use ``RichTextParagraph.add(..., parastyle=...)`` instead to set a paragraph style.
See ``tests/richtext.py`` for a custom character style. ``R()`` is shorthand for ``RichText()``.

The ``RichText()`` or ``R()`` offers newline, new paragraph, and page break features : just use ``\n``, ``\a``, ``\t`` or ``\f`` in the
text, they will be converted accordingly.

There is a specific case for font: if your font is not displayed correctly, it may be because it is defined
only for a region. To know your region, it requires a little work by analyzing the document.xml inside the docx template (this is a zip file).
Use a region name (``ascii``, ``hAnsi``, ``cs``, or ``eastAsia``), a colon, and the font name::

   ch = RichText('测试TEST', font='eastAsia:微软雅黑')

For right-to-left text such as Arabic, Hebrew or Persian, pass ``rtl=True`` to each ``add()`` call (or to ``RichText()``) whose
text is right-to-left. Bold and italic then also apply to the complex-script text, and ``lang`` sets the language::

   rt = RichText('سلام', rtl=True, bold=True, lang='fa-IR')
   rt.add(' دنیا', rtl=True)

``RichTextParagraph.add()`` takes ``rtl=True`` too. It sets the paragraph direction to right-to-left, so the text starts
on the right and punctuation lands where readers expect it::

   rp = RichTextParagraph()
   rp.add(RichText('שלום עולם', rtl=True), rtl=True)

**Important** : When you use ``{{r }}`` it removes the current character styling from your docx template, this means that if
you do not specify a style in ``RichText()``, the style will go back to a microsoft word default style.
This will affect only character styles, not the paragraph styles (MSWord manages this 2 kind of styles).

**IMPORTANT** : Do not use 2 times ``{{r`` in the same run. Use RichText.add()
method to concatenate several strings and styles at python side and only one
``{{r`` at template side.

**Important** : ``RichText`` objects are rendered into xml *before* any filter is applied
thus ``RichText`` are not compatible with Jinja2 filters. You cannot write in your template something like ``{{r <var>|lower }}``.
Only solution is instead to do any filtering into your python code when creating the ``RichText`` object.
The other way around works though: a custom filter can return a ``RichText``, see `Jinja custom filters`_.

Hyperlink with RichText
+++++++++++++++++++++++

You can add an hyperlink to a text by using a Richtext with this syntax::

   tpl=DocxTemplate('your_template.docx')
   rt = RichText('You can add an hyperlink, here to ')
   rt.add('google',url_id=tpl.build_url_id('http://google.com'))

Put ``rt`` in your context, then use ``{{r rt}}`` in your template

RichTextParagraph
-----------------

Use ``RichTextParagraph()`` (or ``RP()``) when you want to set a paragraph style. Pass the ID of a
paragraph style defined in the template as ``parastyle=``. Put ``{{p title }}`` alone in its own
template paragraph and pass the following object in the render context::

   title = RichTextParagraph("Report", parastyle="Heading1")

See ``tests/richtextparagraph.py`` for more examples.


Inline image
------------

You can dynamically add one or many images into your document (tested with JPEG and PNG files).
just add ``{{ <var> }}`` tag in your template where ``<var>`` is an instance of doxtpl.InlineImage::

   myimage = InlineImage(tpl, image_descriptor='test_files/python_logo.png', width=Mm(20), height=Mm(10))

You just have to specify the template object, the image file path and optionally width and/or height.
For height and width you have to use millimeters (Mm), inches (Inches) or points(Pt) class.
Please see tests/inline_image.py for an example.

Footnotes
---------

Put a regular variable where you want Word to display a footnote number,
for example ``The survey ran in May{{ source }}.`` Pass a ``Footnote`` with
the text to print at the bottom of the page.

.. code-block:: python

   from docform import DocxTemplate, Footnote

   tpl = DocxTemplate("report.docx")
   tpl.render({"source": Footnote(tpl, "Survey methods, appendix A.")})
   tpl.save("result.docx")

Each use gets its own footnote, including in loops and in ``render_many()``.
Word numbers these alongside any footnotes already in the template.
The supplied text is plain text. Tabs and line breaks are preserved, and
Jinja expressions in the text stay literal.

Use the variable in a body paragraph or table cell. Word does not allow
footnote references in headers, footers or other footnotes.

Sub-documents
-------------

> Need to install with the subdoc extra: `pip install "docform[subdoc]"`

A template variable can contain a complex subdoc object and be built from scratch using python-docx document methods.
To do so, first, get the sub-document object from your template object, then use it by treating it as a python-docx document object.
See example in `tests/subdoc.py`.

Since V0.12.0, it is now possible to merge an existing .docx as a subdoc, just specify its path when
calling method `new_subdoc()` ::

   tpl = DocxTemplate('templates/merge_docx_master_tpl.docx')
   sd = tpl.new_subdoc('templates/merge_docx_subdoc.docx')

   context = {
       'mysubdoc': sd,
   }

   tpl.render(context)
   tpl.save('output/merge_docx.docx')

In the above example, the content of 'templates/merge_docx_subdoc.docx' will be inserted into the parent document in place of the declared
variable `{{p mysubdoc }}`.

See `tests/merge_docx.py` for full code.

``new_subdoc()`` also takes a file-like object, a python-docx ``Document`` you built in memory, or another ``DocxTemplate``,
for example one you already rendered. No temporary file is needed, and the object you pass is not modified ::

   sub_tpl = DocxTemplate('templates/merge_docx_subdoc.docx')
   sub_tpl.render({'name': 'John'})

   tpl = DocxTemplate('templates/merge_docx_master_tpl.docx')
   tpl.render({'mysubdoc': tpl.new_subdoc(sub_tpl)})

A subdoc is made of paragraphs, so it has to be inserted with the paragraph tag ``{{p mysubdoc }}``, alone in its paragraph.
With a plain ``{{ mysubdoc }}`` the paragraphs end up inside the text of the paragraph that holds the tag: an empty paragraph is left behind
and, if the paragraph also has other content such as a bookmark or formatted text, the generated document may be corrupted and refused by Word.
The same goes for subdocs inserted in a loop: put the tag in its own ``{%p for ... %}`` block and use ``{{p item }}`` inside it.

.. rubric:: Multilevel numbered lists

In Word, create one multilevel list in the template. For example, use decimal
numbers at level 1, lower-case letters at level 2, and lower-case Roman numerals
at level 3. Set the second level to restart after level 1 and the third level to
restart after level 2. Apply that list directly to the paragraph whose only
text is the tag ``{{p items }}``.

Read the numbered paragraph's list ID (``numId``) and use it for every generated
paragraph. Set each paragraph's zero-based list level (``ilvl``) in the subdoc.
With separate numbering IDs for the levels, Word keeps separate counters and
the child numbering can continue under a new parent.

``pip install "docform[subdoc]"`` installs the dependencies for this example.
Use the :download:`example template <../examples/multilevel_list/template.docx>`
and run the :download:`render script <../examples/multilevel_list/render.py>`.
Open the output in Word to see the numbering restart as
``1., a., b., i., ii., 2., a., i.``.

.. literalinclude:: ../examples/multilevel_list/render.py
   :language: python

Locate a template error
-----------------------

If Jinja raises a ``TemplateError`` while rendering the body, a header or
footer, or footnotes, inspect ``exc.docx_part`` and ``exc.docx_lineno``.
For example, a missing value with ``StrictUndefined`` can report ``header``
and line 2. This is a line in the prepared template XML, not a page or line
number in Word. It can be ``None`` if Jinja did not report a location for
that part. The exception type and message are unchanged.

For syntax errors, ``exc.docx_context`` still provides nearby template
text when Jinja supplies a line number. Only log that snippet if the
template text can be shared.

.. _Escaping:

Escaping
--------

By default, no escaping is done : read carefully this chapter if you want to avoid crashes during docx generation.

When you use a ``{{ <var> }}``, under the hood, you are modifying an **XML** word document, this means you cannot use all chars,
especially ``<``, ``>`` and ``&``. In order to use them, you must escape them. There are 4 ways :

   *  ``context = { 'var':R('my text') }`` and ``{{r <var> }}`` in the template (note the ``r``),
   *  ``context = { 'var':'my text'}`` and ``{{ <var>|e }}`` in your word template
   *  ``context = { 'var':escape('my text')}`` and ``{{ <var> }}`` in the template.
   *  enable autoescaping when calling render method: ``tpl.render(context, autoescape=True)`` (default is autoescape=False)

See tests/escape.py example for more informations.

Another solution, if you want to include a listing into your document, that is to escape the text and manage ``\n``, ``\a``, and ``\f``
you can use the ``Listing`` class :

in your python code::

   context = { 'mylisting':Listing('the listing\nwith\nsome\nlines \a and some paragraph \a and special chars : <>&') }

in your docx template just use ``{{ mylisting }}``

With ``Listing()``, you will keep the current character styling (except after a ``\a`` as you start a new paragraph).
Document parts without listing controls skip this conversion; no option is needed.

Replace docx pictures
---------------------

It is not possible to dynamically add images in header/footer, but you can change them.
The idea is to put a dummy picture in your template, render the template as usual, then replace the dummy picture with another one.
You can do that for all medias at the same time.
Note: unless you give a new size, the size and aspect ratio will be the same as the replaced image
Note2 : Specify the filename that has been used to insert the image in the docx template (only its basename, not the full path)

Syntax to replace dummy_header_pic.jpg::

   tpl.replace_pic('dummy_header_pic.jpg','header_pic_i_want.jpg')

To change the displayed size too, pass ``width`` and/or ``height`` (python-docx lengths like ``Mm(30)``, or EMU).
With only one of them, the other is scaled to keep the replaced picture's aspect ratio::

   from docx.shared import Mm

   tpl.replace_pic('dummy_header_pic.jpg', 'header_pic_i_want.jpg', width=Mm(40))


The replacement occurs in headers, footers and the whole document's body.
If you only need to replace pictures, call ``replace_pic()`` and ``save()``
without ``render()``; any template tags in the text stay unchanged.


Replace docx medias
-------------------

It is not possible to dynamically add other medias than images in header/footer, but you can change them.
The idea is to put a dummy media in your template, render the template as usual, then replace the dummy media with another one.
You can do that for all medias at the same time.
Note: for images, the aspect ratio will be the same as the replaced image
Note2 : it is important to have the source media files as they are required to calculate their CRC to find them in the docx.
(dummy file name is not important)

Syntax to replace dummy_header_pic.jpg::

   tpl.replace_media('dummy_header_pic.jpg','header_pic_i_want.jpg')


WARNING : unlike replace_pic() method, dummy_header_pic.jpg MUST exist in the template directory when rendering and saving the generated docx. It must be the same
file as the one inserted manually in the docx template.
The replacement occurs in headers, footers and the whole document's body.

When saving to a path, Docform uses a private temporary directory beside the
output file for media and embedded file replacements. The final archive rewrite
copies unchanged entries in chunks; this does not make the initial document load
or the replacement data streaming.

Replace embedded objects
------------------------

It works like medias replacement, except it is for embedded objects like embedded docx.

Syntax to replace embedded_dummy.docx::

   tpl.replace_embedded('embedded_dummy.docx','embedded_docx_i_want.docx')


WARNING : unlike replace_pic() method, embedded_dummy.docx MUST exist in the template directory when rendering and saving the generated docx. It must be the same
file as the one inserted manually in the docx template.
The replacement occurs in headers, footers and the whole document's body.

Note that `replace_embedded()` may not work on other documents than embedded docx.
Instead, you should use zipname replacement::

   tpl.replace_zipname(
       'word/embeddings/Feuille_Microsoft_Office_Excel1.xlsx',
       'my_excel_file.xlsx')

The zipname is the one you can find when you open docx with WinZip, 7zip (Windows) or unzip -l (Linux).
The zipname starts with "word/embeddings/". Note that the file to be replaced is renamed by MSWord, so you have to guess a little bit...

This works for embedded MSWord file like Excel or PowerPoint file, but won't work for others like PDF, Python or even Text files :
For these ones, MSWord generate an oleObjectNNN.bin file which is no use to be replaced as it is encoded.

Keywords in Word fields
-----------------------

When Word or LibreOffice refreshes a ``DOCPROPERTY Keywords`` field,
it reads the document's built-in Keywords property rather than the
field's cached text. Put the placeholder (for example, ``{{ dob }}``)
in the template's Keywords property so the field still shows the
filled value after printing or exporting to PDF.

Get Defined Variables
---------------------

In order to get the missing variables after rendering use ::

   tpl=DocxTemplate('your_template.docx')
   tpl.render(context_dict)
   set_of_variables = tpl.get_undeclared_template_variables(context=context_dict)

**IMPORTANT** : If `context` is not passed, you will get a set with all keys you need, e.g. to be prompted to a user or written in a file for manual processing.

Docform checks the document body, headers, footers and footnotes for variables.

By default only the top-level names are returned, so ``{{ customer.address.city }}`` gives ``customer``.
Pass ``nested=True`` to follow attribute and key lookups and get dotted paths instead ::

   tpl.get_undeclared_template_variables(nested=True)
   # {'customer.address.city', ...}

   tpl.get_undeclared_template_variables(context=context_dict, nested=True)
   # only the paths that can't be found in context_dict

``foo['bar']`` is reported as ``foo.bar``. Lookups with a variable key like ``rows[i].x`` stop before the
variable key, and method calls like ``data.items()`` stop at ``data``.

Async rendering
---------------

Rendering is CPU and file work, so it blocks the event loop when called from async code like a FastAPI endpoint.
``render_async()`` and ``save_async()`` run ``render()`` and ``save()`` in a worker thread instead::

   import io
   from docform import DocxTemplate

   async def make_report(context):
       tpl = DocxTemplate('my_word_template.docx')
       await tpl.render_async(context)
       out = io.BytesIO()
       await tpl.save_async(out)
       return out.getvalue()

They take the same arguments as ``render()`` and ``save()``. By default they use the event loop's default thread pool.
To limit how many documents are generated at once, pass your own executor::

   from concurrent.futures import ThreadPoolExecutor

   pool = ThreadPoolExecutor(max_workers=4)
   await tpl.render_async(context, executor=pool)

Use one ``DocxTemplate`` per task, the same object must not be rendered or saved from two tasks at the same time.

Multiple rendering
------------------

Since v0.15.0, it is possible to create ``DocxTemplate`` object once and call
``render(context)`` several times. Note that if you want to use replacement
methods like ``replace_media()``, ``replace_embedded()`` and/or ``replace_zipname()``
during multiple rendering, you will have to call ``reset_replacements()``
at rendering loop start.

One document from several contexts
++++++++++++++++++++++++++++++++++

To reuse a template several times in one document, for example one page per article, pass a list of contexts to
``render_many()``. The template stays a plain single-article template, it needs no loop::

    from docform import DocxTemplate

    contexts = [
        {'title': 'Title of 1st article', 'text': 'Brilliant text of the 1st article'},
        {'title': 'Title of 2nd article', 'text': 'The text of the 2nd article'},
    ]

    tpl = DocxTemplate('template.docx')
    tpl.render_many(contexts)
    tpl.save('articles.docx')

Each copy starts on a new page. Use ``page_break=False`` to let the copies follow each other instead.
``jinja_env`` and ``autoescape`` work as in ``render()``.

Numbered lists start over in each copy, and footnotes are filled with the copy's own context.
Some things are shared by the whole document:

- Headers, footers and document properties are rendered with the first context.
- A bookmark is kept only in the first copy, so cross-references in the other copies point there.
- ``replace_pic()`` and the other replacement methods apply to every copy. Use an ``InlineImage`` in the contexts
  for a different picture in each.



Microsoft Word 2016 special cases
---------------------------------

MS Word 2016 will ignore ``\t`` tabulations. This is special to that version.
Libreoffice or Wordpad do not have this problem. The same thing occurs for line
beginning with a jinja2 tag providing spaces : They will be ignored.
To solve these problem, the solution is to use Richtext::

   tpl.render({
       'test_space_r' : RichText('          '),
       'test_tabs_r': RichText(5*'\t'),
   })

And in your template, use the {{r notation::

   {{r test_space_r}} Spaces will be preserved
   {{r test_tabs_r}} Tabs will be displayed


Jinja custom filters
--------------------

``render()`` accepts ``jinja_env`` optional argument : you may pass a jinja environment object.
By this way you will be able to add some custom jinja filters::

    from docform import DocxTemplate
    from jinja2.sandbox import SandboxedEnvironment

    def multiply_by(value, by):
       return value * by

    doc = DocxTemplate("my_word_template.docx")
    context = { 'price_dollars' : 5.00 }
    jinja_env = SandboxedEnvironment()
    jinja_env.filters['multiply_by'] = multiply_by
    doc.render(context,jinja_env)
    doc.save("generated_doc.docx")

Then in your template, you will be able to use::

    Euros price : {{ price_dollars|multiply_by(0.88) }}

A filter can also return a ``RichText`` or an ``InlineImage``. That way the template decides how a value is
shown and the code that builds the context only sends plain data, like a string or a base64 image::

    import base64
    import io

    from docx.shared import Mm
    from docform import DocxTemplate, InlineImage, RichText
    from jinja2.sandbox import SandboxedEnvironment

    doc = DocxTemplate("my_word_template.docx")

    def to_rich_text(value, **props):
        return RichText(value, **props)

    def image_from_base64(value, width_mm):
        return InlineImage(doc, io.BytesIO(base64.b64decode(value)), width=Mm(width_mm))

    jinja_env = SandboxedEnvironment()
    jinja_env.filters['to_rich_text'] = to_rich_text
    jinja_env.filters['image_from_base64'] = image_from_base64
    doc.render({'title': 'Monthly report', 'logo': logo_base64}, jinja_env)

and in the template::

    {{r title|to_rich_text(color='FF0000', bold=True) }}
    {{ logo|image_from_base64(40) }}

A numeric value is shown as text, including zero: for example, ``Decimal("0.00")``
stays ``0.00`` when passed to ``RichText`` or ``RichTextParagraph``.

A filter that returns a ``RichText`` still needs the ``{{r }}`` tag. ``InlineImage`` needs the template object,
so build the filter after creating the ``DocxTemplate``.

Sandboxed rendering
-------------------

Without ``jinja_env``, templates are rendered in Jinja2's ``SandboxedEnvironment``, so a template
can't reach Python internals such as ``__globals__``. Trying raises ``jinja2.exceptions.SecurityError``.
An environment you pass is used as is, so keep it sandboxed when templates come from untrusted users.
For fully trusted templates, ``jinja2.Environment()`` turns the sandbox off. On the command line,
use ``--unsafe``.


Command-line execution
----------------------

One can use `docform` module directly on command line to generate a docx from a template and a json file as a context::

   usage: python -m docform [-h] [-o] [-q] [--unsafe] template_path json_path output_filename

   Make docx file from existing template docx and json data.

   positional arguments:
     template_path    The path to the template docx file.
     json_path        The path to the json file with the data.
     output_filename  The filename to save the generated docx.

   optional arguments:
     -h, --help       show this help message and exit
     -o, --overwrite  If output file already exists, overwrites without asking
                      for confirmation
     -q, --quiet      Do not display unnecessary messages
     --unsafe         Render without the Jinja2 sandbox. Only use this for
                      templates you trust, since they can then run any Python
                      code.


See tests/module_execute.py for an example.

Examples
--------

Complete, runnable examples are in the `examples/` directory, for instance::

   python examples/invoice/render.py

The `tests/` directory has a small script for every feature, with templates in
`tests/templates/`. To render them all into `tests/output/`::

   cd tests/
   python runtests.py

The unit tests run with pytest from the repository root::

   pip install -e ".[subdoc]" pytest
   pytest

.. rubric:: Functions index

.. currentmodule:: docform

.. rubric:: Functions documentation

.. automodule:: docform
   :members:


Indices and tables
==================

* :ref:`genindex`
* :ref:`modindex`
* :ref:`search`

