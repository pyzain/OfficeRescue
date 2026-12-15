#!/usr/bin/env python3
"""Checks the window markup of OfficeRescue without opening a window.

WPF can only be run on Windows. This tool catches the mistakes that are made in markup that is written
without being run: misspelled elements and attributes, values that WPF will not accept, resources and
names that do not exist, event handlers and bindings that need code-behind, and unclosed tags.

    python3 tools/xaml_check.py            # exports the markup with PowerShell, then checks it
    python3 tools/xaml_check.py file.json  # checks an existing export

It does not prove that the window looks right. tools/ and the in-app check (-Mode GuiCheck) do the rest.
"""
import json
import os
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET

X = '{http://schemas.microsoft.com/winfx/2006/xaml}'
P = '{http://schemas.microsoft.com/winfx/2006/xaml/presentation}'

FE = {
    'Width', 'Height', 'MinWidth', 'MinHeight', 'MaxWidth', 'MaxHeight', 'Margin', 'HorizontalAlignment',
    'VerticalAlignment', 'Visibility', 'Opacity', 'IsEnabled', 'ToolTip', 'Cursor', 'Style', 'Tag',
    'ClipToBounds', 'SnapsToDevicePixels', 'UseLayoutRounding', 'FlowDirection', 'Focusable',
    'IsHitTestVisible', 'x:Name', 'x:Key', 'Grid.Row', 'Grid.Column', 'Grid.RowSpan', 'Grid.ColumnSpan',
    'Canvas.Left', 'Canvas.Top', 'Panel.ZIndex', 'RenderTransformOrigin', 'TextElement.FontWeight',
    'TextElement.Foreground', 'TextElement.FontSize', 'RenderOptions.BitmapScalingMode',
}
CONTROL = FE | {
    'Background', 'Foreground', 'BorderBrush', 'BorderThickness', 'FontFamily', 'FontSize', 'FontWeight',
    'FontStyle', 'Padding', 'HorizontalContentAlignment', 'VerticalContentAlignment', 'IsTabStop',
    'TabIndex', 'Template', 'Content',
}
SHAPE = FE | {'Fill', 'Stroke', 'StrokeThickness', 'StrokeStartLineCap', 'StrokeEndLineCap', 'StrokeLineJoin'}

ALLOWED = {
    'Window': CONTROL | {'Title', 'Icon', 'WindowStartupLocation', 'ResizeMode', 'WindowStyle', 'ShowInTaskbar'},
    'Border': FE | {'Background', 'BorderBrush', 'BorderThickness', 'CornerRadius', 'Padding'},
    'Button': CONTROL | {'IsDefault', 'IsCancel'},
    'Canvas': FE | {'Background'},
    'CheckBox': CONTROL | {'IsChecked', 'IsThreeState'},
    'ColumnDefinition': {'Width', 'MinWidth', 'MaxWidth'},
    'RowDefinition': {'Height', 'MinHeight', 'MaxHeight'},
    'ComboBox': CONTROL | {'IsEditable', 'IsReadOnly', 'SelectedIndex', 'Text', 'MaxDropDownHeight'},
    'ContentPresenter': FE | {'Content', 'ContentSource', 'RecognizesAccessKey'},
    'ControlTemplate': {'TargetType'},
    'DoubleAnimation': {'Duration', 'From', 'To', 'Storyboard.TargetProperty', 'Storyboard.TargetName', 'RepeatBehavior', 'AutoReverse', 'BeginTime'},
    'Ellipse': SHAPE,
    'EventTrigger': {'RoutedEvent'},
    'Expander': CONTROL | {'Header', 'IsExpanded'},
    'Grid': FE | {'Background'},
    'Image': FE | {'Source', 'Stretch'},
    'Path': SHAPE | {'Data'},
    'Polyline': SHAPE | {'Points'},
    'ProgressBar': CONTROL | {'Minimum', 'Maximum', 'Value', 'IsIndeterminate'},
    'RadioButton': CONTROL | {'GroupName', 'IsChecked'},
    'ScrollViewer': CONTROL | {'HorizontalScrollBarVisibility', 'VerticalScrollBarVisibility'},
    'Setter': {'Property', 'Value', 'TargetName'},
    'SolidColorBrush': {'Color', 'x:Key', 'Opacity'},
    'StackPanel': FE | {'Orientation', 'Background'},
    'Storyboard': {'RepeatBehavior', 'AutoReverse', 'Duration', 'BeginTime'},
    'Style': {'TargetType', 'BasedOn', 'x:Key'},
    'TextBlock': FE | {'Text', 'FontSize', 'FontWeight', 'FontFamily', 'Foreground', 'Background', 'TextWrapping', 'TextAlignment', 'TextTrimming', 'Padding', 'FontStyle', 'LineHeight'},
    'TextBox': CONTROL | {'Text', 'IsReadOnly', 'TextWrapping', 'AcceptsReturn', 'HorizontalScrollBarVisibility', 'VerticalScrollBarVisibility', 'MaxLines', 'MinLines'},
    'Trigger': {'Property', 'Value'},
    'WrapPanel': FE | {'Orientation', 'ItemWidth', 'ItemHeight'},
    'BeginStoryboard': set(),
}
# elements whose children are property elements or content, by parent: parent -> allowed child names
CHILDREN = {
    'Window': {'Window.Resources', 'Grid', 'Border', 'StackPanel', 'DockPanel'},
    'Window.Resources': {'SolidColorBrush', 'Style'},
    'Style': {'Setter', 'Style.Triggers'},
    'Setter': {'Setter.Value'},
    'Setter.Value': {'ControlTemplate'},
    'ControlTemplate': {'Border', 'Grid', 'ContentPresenter', 'ControlTemplate.Triggers', 'StackPanel', 'TextBlock', 'Ellipse'},
    'ControlTemplate.Triggers': {'Trigger'},
    'Trigger': {'Setter'},
    'Ellipse': {'Ellipse.Triggers'},
    'Ellipse.Triggers': {'EventTrigger'},
    'EventTrigger': {'BeginStoryboard'},
    'BeginStoryboard': {'Storyboard'},
    'Storyboard': {'DoubleAnimation'},
    'Grid': {'Grid.ColumnDefinitions', 'Grid.RowDefinitions'},
    'Grid.ColumnDefinitions': {'ColumnDefinition'},
    'Grid.RowDefinitions': {'RowDefinition'},
}
CONTENT_PARENTS = {'Grid', 'StackPanel', 'WrapPanel', 'Canvas', 'Border', 'ScrollViewer', 'Expander', 'Button', 'CheckBox', 'RadioButton', 'ComboBox', 'Window', 'ControlTemplate'}

ENUMS = {
    'Visibility': {'Visible', 'Hidden', 'Collapsed'},
    'HorizontalAlignment': {'Left', 'Center', 'Right', 'Stretch'},
    'VerticalAlignment': {'Top', 'Center', 'Bottom', 'Stretch'},
    'HorizontalContentAlignment': {'Left', 'Center', 'Right', 'Stretch'},
    'VerticalContentAlignment': {'Top', 'Center', 'Bottom', 'Stretch'},
    'TextWrapping': {'Wrap', 'NoWrap', 'WrapWithOverflow'},
    'TextAlignment': {'Left', 'Right', 'Center', 'Justify'},
    'FontWeight': {'Thin', 'ExtraLight', 'UltraLight', 'Light', 'Normal', 'Regular', 'Medium', 'DemiBold', 'SemiBold', 'Bold', 'ExtraBold', 'UltraBold', 'Black', 'Heavy', 'ExtraBlack', 'UltraBlack'},
    'TextElement.FontWeight': None,  # same as FontWeight, set below
    'Orientation': {'Horizontal', 'Vertical'},
    'WindowStartupLocation': {'Manual', 'CenterScreen', 'CenterOwner'},
    'StrokeLineJoin': {'Miter', 'Bevel', 'Round'},
    'StrokeStartLineCap': {'Flat', 'Square', 'Round', 'Triangle'},
    'StrokeEndLineCap': {'Flat', 'Square', 'Round', 'Triangle'},
    'HorizontalScrollBarVisibility': {'Disabled', 'Auto', 'Hidden', 'Visible'},
    'VerticalScrollBarVisibility': {'Disabled', 'Auto', 'Hidden', 'Visible'},
    'RenderOptions.BitmapScalingMode': {'Unspecified', 'LowQuality', 'HighQuality', 'Linear', 'Fant', 'NearestNeighbor'},
    'RoutedEvent': {'Loaded', 'Unloaded', 'MouseEnter', 'MouseLeave'},
}
ENUMS['TextElement.FontWeight'] = ENUMS['FontWeight']
BOOLS = {'IsChecked', 'IsEditable', 'IsExpanded', 'IsReadOnly', 'ClipToBounds', 'SnapsToDevicePixels', 'UseLayoutRounding', 'AutoReverse', 'IsEnabled', 'Focusable', 'IsHitTestVisible', 'IsIndeterminate', 'IsDefault', 'IsCancel', 'IsThreeState', 'AcceptsReturn'}
NUMBERS = {'Width', 'Height', 'MinWidth', 'MinHeight', 'MaxWidth', 'MaxHeight', 'FontSize', 'StrokeThickness', 'Minimum', 'Maximum', 'Opacity', 'From', 'To', 'Grid.Row', 'Grid.Column', 'Grid.RowSpan', 'Grid.ColumnSpan'}
THICKNESS = {'Margin', 'Padding', 'BorderThickness'}
COLORS = {'Background', 'Foreground', 'BorderBrush', 'Fill', 'Stroke', 'Color'}
NAMED_COLORS = {'White', 'Black', 'Transparent', 'Red', 'Green', 'Blue', 'Gray', 'Orange'}
TRIGGER_PROPS = {'IsMouseOver', 'IsPressed', 'IsEnabled', 'IsChecked', 'IsKeyboardFocused', 'IsFocused', 'IsSelected', 'IsDefaulted', 'IsExpanded', 'IsHitTestVisible'}
SETTER_PROPS = {a for a in CONTROL if ':' not in a and '.' not in a} | {
    'CornerRadius', 'TextElement.Foreground', 'Opacity', 'Visibility', 'Template', 'Foreground', 'Background',
    'BorderBrush', 'Fill', 'Stroke', 'StrokeThickness', 'TextDecorations', 'TextWrapping', 'TextTrimming',
    'TextAlignment', 'Text', 'LineHeight',
}
TEMPLATE_BINDING = re.compile(r'^\{TemplateBinding\s+([A-Za-z]+)\}$')
BRUSH_REF = re.compile(r'^\{StaticResource\s+([A-Za-z0-9_]+)\}$')
HEX = re.compile(r'^#([0-9A-Fa-f]{3}|[0-9A-Fa-f]{4}|[0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$')
NUM = re.compile(r'^-?\d+(\.\d+)?$')


class Report:
    def __init__(self):
        self.errors = []
        self.warnings = []

    def err(self, where, msg):
        self.errors.append('%s: %s' % (where, msg))

    def warn(self, where, msg):
        self.warnings.append('%s: %s' % (where, msg))


def local(tag):
    return tag.split('}')[-1]


def attr_name(a):
    if a.startswith(X):
        return 'x:' + a[len(X):]
    if a.startswith('{'):
        return a.split('}')[-1]
    return a


def check_value(rep, where, el, name, val, keys, in_template=False):
    if '{Binding' in val or '{x:Bind' in val:
        rep.err(where, '%s uses data binding (%s=%s); all text is set from code' % (el, name, val))
        return
    m = BRUSH_REF.match(val)
    if m:
        if m.group(1) not in keys:
            rep.err(where, '%s %s refers to resource "%s" that does not exist' % (el, name, m.group(1)))
        return
    tb = TEMPLATE_BINDING.match(val)
    if tb:
        if not in_template:
            rep.err(where, '%s %s uses {TemplateBinding} outside a ControlTemplate' % (el, name))
        elif tb.group(1) not in SETTER_PROPS:
            rep.err(where, '%s %s binds to "%s", which is not a control property I know' % (el, name, tb.group(1)))
        return
    if val.startswith('{'):
        rep.err(where, '%s %s has a markup extension I do not know: %s' % (el, name, val))
        return
    if name in ENUMS and ENUMS[name] is not None:
        if val not in ENUMS[name]:
            rep.err(where, '%s %s="%s" is not one of %s' % (el, name, val, sorted(ENUMS[name])))
    elif name in BOOLS:
        if val not in ('True', 'False', 'true', 'false'):
            rep.err(where, '%s %s="%s" is not True/False' % (el, name, val))
    elif name in THICKNESS:
        parts = re.split(r'[,\s]+', val.strip())
        if len(parts) not in (1, 2, 4) or not all(NUM.match(p) for p in parts):
            rep.err(where, '%s %s="%s" is not a thickness (1, 2 or 4 numbers)' % (el, name, val))
    elif name == 'CornerRadius':
        parts = re.split(r'[,\s]+', val.strip())
        if len(parts) not in (1, 4) or not all(NUM.match(p) for p in parts):
            rep.err(where, '%s CornerRadius="%s" is not 1 or 4 numbers' % (el, val))
    elif name in COLORS:
        if not (HEX.match(val) or val in NAMED_COLORS):
            rep.err(where, '%s %s="%s" is not a colour I can verify (use #RRGGBB or a short name)' % (el, name, val))
    elif name in ('Width', 'Height', 'MinWidth', 'MinHeight', 'MaxWidth', 'MaxHeight') and el in ('ColumnDefinition', 'RowDefinition'):
        if not (val == 'Auto' or val == '*' or re.match(r'^\d+(\.\d+)?\*?$', val)):
            rep.err(where, '%s %s="%s" is not a grid length' % (el, name, val))
    elif name in NUMBERS:
        if not NUM.match(val):
            rep.err(where, '%s %s="%s" is not a number' % (el, name, val))
    elif name == 'Duration':
        if not re.match(r'^\d+:\d+:\d+(\.\d+)?$', val):
            rep.err(where, '%s Duration="%s" is not h:mm:ss' % (el, val))
    elif name == 'RepeatBehavior':
        if not (val == 'Forever' or re.match(r'^\d+(\.\d+)?x$', val) or re.match(r'^\d+:\d\d:\d\d$', val)):
            rep.err(where, '%s RepeatBehavior="%s" is not valid' % (el, val))
    elif name == 'Data':
        if not re.match(r'^[MmLlHhVvCcSsQqTtAaZz0-9eE,.\s-]+$', val):
            rep.err(where, 'Path Data="%s" has characters a path cannot have' % val)


def walk(rep, where, root, keys, in_template, names, targets):
    stack = [(root, None, in_template)]
    while stack:
        el, parent, tmpl = stack.pop()
        tag = local(el.tag)
        if el is root and tag != 'Window' and not where.startswith('window'):
            pass
        if '.' in tag and tag.split('.')[0] in ALLOWED and tag not in ('Window.Resources',):
            pass  # property element such as Grid.ColumnDefinitions: checked through CHILDREN
        elif tag in ALLOWED:
            allowed = ALLOWED[tag]
            for a, v in el.attrib.items():
                n = attr_name(a)
                if n.startswith('xmlns'):
                    continue
                if n not in allowed:
                    rep.err(where, '<%s> has no attribute "%s"' % (tag, n))
                    continue
                check_value(rep, where, tag, n, v, keys, tmpl)
        elif tag in ('Window.Resources',) or tag in {k for v in CHILDREN.values() for k in v if '.' in k}:
            pass
        else:
            rep.err(where, 'element <%s> is not in the list of elements this window may use' % tag)
        if tag == 'Setter':
            prop = el.attrib.get('Property', '')
            if prop not in SETTER_PROPS and prop not in TRIGGER_PROPS:
                rep.err(where, 'Setter Property="%s" is not a property I know for these controls' % prop)
            if 'TargetName' in el.attrib:
                targets.append((where, el.attrib['TargetName'], el))
        if tag == 'Trigger':
            prop = el.attrib.get('Property', '')
            if prop not in TRIGGER_PROPS:
                rep.err(where, 'Trigger Property="%s" is not a property I know' % prop)
        if tag == 'DoubleAnimation' and 'Storyboard.TargetName' in el.attrib:
            targets.append((where, el.attrib['Storyboard.TargetName'], el))
        nm = el.attrib.get(X + 'Name')
        if nm is not None and not tmpl:
            names.append((where, nm))
        for ch in el:
            ctag = local(ch.tag)
            if tag in CHILDREN:
                if ctag not in CHILDREN[tag] and not (tag in CONTENT_PARENTS and ctag in ALLOWED and ctag not in ('Setter', 'Trigger')):
                    rep.err(where, '<%s> may not contain <%s> here' % (tag, ctag))
            elif tag in CONTENT_PARENTS or '.' in tag:
                pass
            elif tag in ALLOWED and tag not in ('TextBlock', 'TextBox', 'Image', 'Ellipse', 'Path', 'Polyline', 'ProgressBar', 'ContentPresenter', 'ColumnDefinition', 'RowDefinition', 'Setter', 'DoubleAnimation'):
                pass
            else:
                rep.err(where, '<%s> may not contain <%s>' % (tag, ctag))
            stack.append((ch, el, tmpl or tag == 'ControlTemplate'))
        if el.text and el.text.strip() and tag not in ('Setter.Value',):
            rep.err(where, 'stray text inside <%s>: "%s"' % (tag, el.text.strip()[:30]))


def template_names(root):
    out = {}
    for tpl in root.iter(P + 'ControlTemplate'):
        out[id(tpl)] = {n.attrib[X + 'Name'] for n in tpl.iter() if (X + 'Name') in n.attrib}
    return out


def check(data):
    rep = Report()
    win = data['window']
    snippets = {k: v for k, v in data.items() if k not in ('window', 'names')}
    try:
        root = ET.fromstring(win)
    except ET.ParseError as ex:
        rep.err('window', 'not well-formed XML: %s' % ex)
        return rep
    if local(root.tag) != 'Window':
        rep.err('window', 'root is <%s>, expected <Window>' % local(root.tag))
    if root.tag != P + 'Window':
        rep.err('window', 'default namespace is not the WPF one')
    if root.attrib.get('{http://www.w3.org/2000/xmlns/}x') is None and 'xmlns:x' not in win:
        rep.err('window', 'xmlns:x is not declared')
    keys = {n.attrib[X + 'Key'] for n in root.iter() if (X + 'Key') in n.attrib}
    names, targets = [], []
    walk(rep, 'window', root, keys, False, names, targets)

    declared = [n for _, n in names]
    listed = list(data['names'])
    for n in listed:
        if n not in declared:
            rep.err('window', 'code looks up "%s" but the markup does not declare it' % n)
    for n in declared:
        if n not in listed:
            rep.err('window', 'markup declares "%s" but the code never looks it up' % n)
    dupes = {n for n in declared if declared.count(n) > 1}
    for n in sorted(dupes):
        rep.err('window', 'name "%s" is declared more than once' % n)
    for n in listed:
        if listed.count(n) > 1:
            rep.err('window', 'name "%s" is listed twice' % n)

    # trigger targets must exist in their own template
    for tpl in root.iter(P + 'ControlTemplate'):
        inside = {n.attrib[X + 'Name'] for n in tpl.iter() if (X + 'Name') in n.attrib}
        for st in tpl.iter(P + 'Setter'):
            t = st.attrib.get('TargetName')
            if t and t not in inside:
                rep.err('window', 'a template Setter targets "%s", which is not in that template' % t)

    # styles: BasedOn and TargetType
    for st in root.iter(P + 'Style'):
        tt = st.attrib.get('TargetType')
        if tt is None:
            rep.err('window', 'a <Style> has no TargetType')
        elif tt not in ALLOWED:
            rep.err('window', 'Style TargetType "%s" is not a control this window knows' % tt)
        if 'x:Key' not in st.attrib and (X + 'Key') not in st.attrib:
            rep.warn('window', 'a <Style> for %s has no x:Key (it applies to all of them)' % tt)
    # every Style="{StaticResource K}" must name a Style, not a brush, and the other way round
    style_keys = {n.attrib[X + 'Key'] for n in root.iter(P + 'Style') if (X + 'Key') in n.attrib}
    brush_keys = {n.attrib[X + 'Key'] for n in root.iter(P + 'SolidColorBrush') if (X + 'Key') in n.attrib}
    for n in root.iter():
        v = n.attrib.get('Style')
        if v:
            m = BRUSH_REF.match(v)
            if m and m.group(1) not in style_keys:
                rep.err('window', '<%s Style="%s"> does not name a style' % (local(n.tag), v))
        for a in ('Background', 'Foreground', 'BorderBrush', 'Fill', 'Stroke'):
            v = n.attrib.get(a)
            if v:
                m = BRUSH_REF.match(v)
                if m and m.group(1) not in brush_keys:
                    rep.err('window', '<%s %s="%s"> does not name a brush' % (local(n.tag), a, v))
    # the style of a control must fit the control
    for n in root.iter():
        v = n.attrib.get('Style')
        m = BRUSH_REF.match(v) if v else None
        if m:
            for st in root.iter(P + 'Style'):
                if st.attrib.get(X + 'Key') == m.group(1):
                    tt = st.attrib.get('TargetType')
                    if tt != local(n.tag):
                        rep.err('window', '<%s> uses style "%s", which is made for %s' % (local(n.tag), m.group(1), tt))

    # snippets: stand-alone, no resources, no names
    for k, v in snippets.items():
        try:
            r = ET.fromstring(v)
        except ET.ParseError as ex:
            rep.err(k, 'not well-formed XML: %s' % ex)
            continue
        if r.tag.startswith('{') is False or not r.tag.startswith(P):
            rep.err(k, 'the root has no WPF namespace, so the parser would refuse it')
        if 'StaticResource' in v or '{Binding' in v:
            rep.err(k, 'a stand-alone snippet cannot use resources or bindings')
        walk(rep, k, r, set(), False, [], [])
        if len([n for n in r.iter() if (X + 'Name') in n.attrib]) > 0:
            rep.err(k, 'snippets must not declare names (they are created many times)')
        for t in r.iter(P + 'TextBlock'):
            if 'Text' in t.attrib:
                rep.err(k, 'a snippet TextBlock has fixed text; the window must fill the text from code')

    if '{Binding' in win or 'Click=' in win or 'Loaded=' in win.replace('RoutedEvent="Loaded"', ''):
        rep.err('window', 'event handlers or bindings need code-behind, which this window does not have')
    for i in re.finditer(r'[^\x00-\x7f]', win):
        rep.err('window', 'non-ASCII character U+%04X in the markup' % ord(i.group(0)))
        break
    return rep


def main():
    if len(sys.argv) > 1:
        path = sys.argv[1]
    else:
        here = os.path.dirname(os.path.abspath(__file__))
        path = os.path.join(tempfile.mkdtemp(), 'xaml.json')
        env = dict(os.environ, DOTNET_SYSTEM_GLOBALIZATION_INVARIANT='1')
        r = subprocess.run(['pwsh', '-NoProfile', '-File', os.path.join(here, 'Export-Xaml.ps1'), '-Out', path], env=env, capture_output=True, text=True)
        if r.returncode != 0 or not os.path.exists(path):
            print('export failed:', r.stdout[-500:], r.stderr[-500:])
            return 2
    with open(path, encoding='utf-8') as f:
        data = json.load(f)
    rep = check(data)
    for w in rep.warnings:
        print('warn ', w)
    for e in rep.errors:
        print('ERROR', e)
    n = len([k for k in data if k != 'names'])
    print('%d markup pieces checked, %d error(s), %d warning(s)' % (n, len(rep.errors), len(rep.warnings)))
    return 1 if rep.errors else 0


if __name__ == '__main__':
    sys.exit(main())
