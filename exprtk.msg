TSynExprTkSyn
tk
IdentStart '*', 'a'..'z', 'A'..'Z':: '*', '0'..'9', 'a'..'z', 'A'..'Z'::
TOKENTYPES
Identifier
Comment
String
Number
Operator
Space
KEYS
if
else
for
while
do
var
function
return
break
continue
and
or
not
nand
nor
xor
xnor
mand
mor
pi
e
ENCLOSEDBY
Comment,LineComment,//
Comment,LineComment,#
String,String,'',
CHARS
case '/' of
  '/':
    TokenKind := tkComment;
    FCommentState := csComment;
    while (FCommentState = csComment) and (Run <= FLineLen) do
    begin
      if FLineText[Run] in [#10, #13] then
      begin
        FCommentState := csNone;
        Dec(Run);
      end;
      Inc(Run);
    end;
end;
|><|   