/**
 * The instructions of the code in Excel 5.0/95 modules. Their numbers and
 * operands were worked out by comparing the code of workbooks saved for both
 * formats with the source that the newer format keeps.
 *
 * A name is followed by the operands: `n` a name, `x` a number, `t` a type,
 * `v` a variable, `p` a procedure, `u` a user-defined type, `s` text, `c` a
 * column and text, `d` four and `q` eight bytes.
 *
 * @module vba3-opcodes
 */

export const VBA3_OPCODES: readonly string[] = (
	'Imp Eqv Xor Or And = <> <= >= < > + - Mod \\ * / & Like ^ Is Not Neg Abs Fix Int Sgn Len LenB Paren Sharp ' +
	'LoadLeft:n Load:n Member:n Bang:n Index:x Call:nx CallMember:nx CallBang:nx ' +
	'Store:n StoreMember:n StoreBang:n StoreIndex:x StoreArgs:nx StoreMemberArgs:nx StoreBangArgs:nx ' +
	'Set:n SetMember:n SetBang:n SetIndex:x SetArgs:nx SetMemberArgs:nx SetBangArgs:nx ' +
	'WithMember:n WithBang:n WithCall:nx WithCallBang:nx StoreWith:n StoreWithBang:n StoreWithArgs:nx StoreWithBangArgs:nx ' +
	'SetWith:n SetWithBang:n SetWithArgs:nx SetWithBangArgs:nx Do_:nx DoMember:nx DoWithMember:nx ' +
	'Colon:x Then_ Separator:x Case CaseTo Case> Case< Case>= Case<= Case<> Case= CaseElse CaseDone Circle:x Close:x CloseAll ' +
	'Convert ConvertVariant Context:x Debug DefType:xx Dim DimNext Do DoEvents DoUntil DoWhile Else ElseBlock ElseIf ElseIfType:t End EndContext ' +
	'EndFunction EndIf EndIfBlock EndImmediate EndProperty EndSelect EndSub EndType EndWith Erase:x Error ' +
	'ExitDo ExitFor ExitFunction ExitProperty ExitSub CurDir Dir Empty0 Empty1 ErrorFn Format FreeFile InStr InStr3 InStr4 InStrB InStrB3 InStrB4 ' +
	'LBound:x Mid MidB StrComp StrComp3 StringVariant String UBound:x For ForEach ForEachAs:t ForStep Procedure:p ProcedureSave:p Get GoSub:n GoTo:n ' +
	'If IfBlock TypeOf:t IfType:t Input InputDone InputItem Label:n Let Line:x Continue:s LineInput LineNumber:n ' +
	'Currency:q Date:q Default Number:x NumberLong:d Hex:x HexLong:d Nothing Octal:x OctalLong:d Single:d Double:q SmallInt Text:s Special Lock Loop LoopUntil LoopWhile LSet ' +
	'Me MeImplicit RedimMember:nxt RedimWith:nxt RedimMemberAs:nxt RedimWithAs:nxt MidStatement MidBStatement Name New:t Next NextVariable OnError:n OnGoSub:s OnGoTo:s ' +
	'Open:x Option OptionBase ByVal Omitted Named:n PrintChannel PrintComma PrintEnd PrintItemComma PrintItemLine PrintItemSemicolon PrintLine PrintObject PrintSemicolon ' +
	'Spc Tab PrintTabComma PSet:x Put Comment:c Redim:nxt RedimAs:nxt Raw:s Rem:s Resume:n Return RSet Scale:x Seek SelectCase SelectIs:t SelectType SetStatement ' +
	'Stack:xx Stop Type:u Unlock Variable:v Wend While With Write'
).split(' ');
